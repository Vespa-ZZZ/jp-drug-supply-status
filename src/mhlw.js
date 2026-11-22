import ExcelJS from 'exceljs';
import * as cheerio from 'cheerio';

export const PAGE_URL = 'https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/kenkou_iryou/iryou/kouhatu-iyaku/04_00003.html';
export const HOST = 'www.mhlw.go.jp';
export const SOURCE = 'Ministry of Health, Labour and Welfare (MHLW), Japan — 医療用医薬品供給状況 (supply status of prescription drugs). Licensed under PDL1.0; processed by this Actor.';

// Header markers (whitespace removed). Columns are located by these labels, never by position.
const HEADERS = {
    drugCategory: '①薬剤区分',
    therapeuticClass: '②薬効分類',
    ingredient: '③成分名',
    strength: '④規格単位',
    yjCode: '⑤YJコード',
    productName: '⑥品名',
    manufacturer: '⑦製造販売業者名',
    productType: '⑧製品区分',
    basicDrug: '⑨基礎的医薬品',
    stableSupply: '⑩（重要）供給確保医薬品',
    nhiDate: '⑪薬価収載年月日',
    shipment: '⑫製造販売業者の「出荷対応」の状況',
    shipmentUpdated: '⑬当該品目の⑫の情報を更新した日',
    reason: '⑭限定出荷/供給停止の理由',
    outlook: '⑮限定出荷の解除見込み',
    outlookNote: '⑯限定出荷の解除見込み',
    volume: '⑰製造販売業者の「出荷量」の現在の状況',
    volumeTiming: '⑱製造販売業者の「出荷量」の改善（増加）見込み時期',
    volumeAmount: '⑲⑱を任意選択した場合の「出荷量」の改善（増加）見込み量',
    otherUpdated: '⑳当該品目の⑫以外の情報を更新した日',
    newFlag: '今回掲載時の更新有無',
};

export const DRUG_CATEGORIES = { internal: '内用薬', external: '外用薬', injection: '注射薬' };
export const SHIPMENT_STATUSES = ['normal', 'limited', 'suspended'];
// 12-character YJ codes, or X + 5 digits used in the MHLW list for medical gases (e.g. liquid oxygen).
export const YJ_PATTERN = /^(?:[0-9A-Z]{12}|X[0-9]{5})$/;

const compact = (s) => String(s ?? '').replace(/\s+/g, '');

/** Plain value of an ExcelJS cell (rich text, formulas and hyperlinks flattened). */
export function cellValue(v) {
    if (v === null || v === undefined) return null;
    if (v instanceof Date) return v;
    if (typeof v === 'object') {
        if (Array.isArray(v.richText)) return v.richText.map((t) => t.text).join('');
        if ('result' in v) return cellValue(v.result);
        if ('text' in v) return cellValue(v.text);
        if ('error' in v) return null;
        return null;
    }
    return v;
}

/** Trimmed text, or null for empty cells and placeholder dashes such as "７．－" / "エ. －". */
export function text(v) {
    const x = cellValue(v);
    if (x === null) return null;
    const s = String(x instanceof Date ? x.toISOString().slice(0, 10) : x).trim();
    if (!s || /^(?:[0-9０-９]+[．.]|[ア-ン][．.])?\s*[－\-ー―]$/.test(s)) return null;
    return s;
}

/** Excel serial number or Date → YYYY-MM-DD; anything else → null. */
export function excelDate(v) {
    const x = cellValue(v);
    if (x instanceof Date) return Number.isNaN(x.getTime()) ? null : x.toISOString().slice(0, 10);
    if (typeof x === 'number' && Number.isFinite(x) && x >= 1 && x < 80000) {
        return new Date(Date.UTC(1899, 11, 30) + Math.round(x) * 864e5).toISOString().slice(0, 10);
    }
    return null;
}

// Known labels, compared after NFKC normalisation and whitespace removal. Unknown labels are a format change.
const norm = (s) => String(s ?? '').normalize('NFKC').replace(/\s+/g, '');
const STATUS_LABELS = new Map([
    ['①通常出荷', { status: 'normal', limitedReason: null }],
    ['②限定出荷（自社の事情）', { status: 'limited', limitedReason: 'own_circumstances' }],
    ['③限定出荷（他社品の影響）', { status: 'limited', limitedReason: 'other_products_impact' }],
    ['④限定出荷（その他）', { status: 'limited', limitedReason: 'other' }],
    ['⑤供給停止', { status: 'suspended', limitedReason: null }],
].map(([k, v]) => [norm(k), v]));
const VOLUME_LABELS = new Map([
    ['Aプラス．出荷量増加', 'increased'], ['A．出荷量通常', 'normal'], ['B．出荷量減少', 'decreased'],
    ['C．出荷停止', 'stopped'], ['D．薬価削除予定', 'delisting_planned'],
].map(([k, v]) => [norm(k), v]));

/** Exact label → normalised status; undefined for an unknown label, null for an empty cell. */
export function shipmentStatusOf(s) {
    if (!s) return { status: null, limitedReason: null };
    return STATUS_LABELS.get(norm(s));
}

export function shipmentVolumeOf(s) {
    if (!s) return null;
    return VOLUME_LABELS.has(norm(s)) ? VOLUME_LABELS.get(norm(s)) : undefined;
}

const REASONS = [
    ['需要増', 'demand_increase'], ['原材料', 'raw_materials'], ['製造トラブル', 'manufacturing_problem'],
    ['品質トラブル', 'quality_problem'], ['行政処分', 'regulatory_action'], ['薬価削除', 'nhi_delisting'], ['その他', 'other'],
];
export const reasonOf = (s) => (s ? (REASONS.find(([k]) => s.includes(k))?.[1] ?? null) : null);

export function outlookOf(s) {
    if (!s) return null;
    if (s.includes('あり')) return 'expected';
    if (s.includes('なし')) return 'not_expected';
    if (s.includes('未定')) return 'undecided';
    return null;
}

/** Strip e-mail addresses and phone numbers from free text (official notes are otherwise kept as published). */
export function redactContacts(s) {
    if (!s) return s;
    // Matched directly on the original text (half- and full-width characters), so only the contact itself is replaced.
    const D = '[0-9０-９]';
    // Between digit groups: up to two separator characters (hyphens, brackets, dots, spaces or a line break in the cell).
    const S = '[\\s\\-‐－ー―−().（）．・]{0,2}';
    const digits = (n) => `(?:${S}${D}){${n}}`;
    const email = /[A-Za-z0-9ａ-ｚＡ-Ｚ０-９._%+\-＿．]+[@＠][A-Za-z0-9ａ-ｚＡ-Ｚ０-９.\-．]+[.．][A-Za-zａ-ｚＡ-Ｚ]{2,}/g;
    // Japanese numbers have a fixed length: 0X0 mobile/IP numbers have 11 digits, other numbers 10 (with +81 the
    // leading 0 is dropped, optionally written "(0)"). Fixed lengths keep each number's boundary, so a following "2月"
    // or a second number is not swallowed.
    const domestic = `[0０](?:[5789５７８９][0０]${digits(8)}|[1-9１-９]${digits(8)})`;
    const intl = `[+＋]${S}[8８][1１]${S}(?:[(（][0０][)）])?${S}(?:[5789５７８９][0０]${digits(8)}|[1-9１-９]${digits(8)})`;
    const phone = new RegExp(`(?<![0-9０-９])(?:${intl}|${domestic})(?![0-9０-９])`, 'g');
    return s.replace(email, '[email removed]').replace(phone, '[phone removed]');
}

/**
 * Find the current supply-status workbook link on the MHLW page: the link labelled "医療用医薬品供給状況（令和…現在）"
 * with the latest date, whose file-name date (YYMMDD) must exist and agree. Fails when this cannot be established.
 */
export function workbookLink(html) {
    const $ = cheerio.load(html);
    const links = $('a[href]').map((_, a) => ({ href: $(a).attr('href'), label: $(a).text() })).get()
        .filter((l) => /iyakuhinkyoukyu[^/]*\.xlsx$/i.test(l.href));
    if (!links.length) return null;
    // The official link reads "医療用医薬品供給状況（令和８年11月20日現在）". The current file is the one whose label
    // carries the latest date; its file-name date must agree. Links without such a label (older or reference files) are
    // not candidates.
    const candidates = links.map((l) => {
        const url = new URL(l.href, PAGE_URL);
        if (url.protocol !== 'https:' || url.hostname !== HOST) throw new Error(`Unexpected workbook host: ${url.hostname}`);
        const label = l.label.normalize('NFKC').replace(/\s+/g, '');
        const m = /医療用医薬品供給状況\(令和(\d{1,2})年(\d{1,2})月(\d{1,2})日現在\)/.exec(label);
        const labelDate = m ? isoDateOf(2018 + Number(m[1]), Number(m[2]), Number(m[3])) : null;
        return { url: url.href, labelDate, fileDate: publicationDateOf(url.href), oldOrReference: /旧|過去|参考/.test(label) };
    }).filter((c) => c.labelDate && !c.oldOrReference);
    if (!candidates.length) throw new Error('No supply-status workbook link with an "as of" date was found on the MHLW page (layout changed?).');
    const newest = candidates.map((c) => c.labelDate).sort().at(-1);
    const current = [...new Map(candidates.filter((c) => c.labelDate === newest).map((c) => [c.url, c])).values()];
    if (current.length !== 1) throw new Error(`Several supply-status workbooks are dated ${newest}; cannot tell which file is current.`);
    if (!current[0].fileDate) throw new Error(`The current workbook file name has no valid YYMMDD date (${current[0].url}); cannot confirm it is current.`);
    if (current[0].fileDate !== newest) {
        throw new Error(`The current workbook link says ${newest} but its file name says ${current[0].fileDate}; cannot tell which file is current.`);
    }
    return current[0].url;
}

function isoDateOf(y, m, d) {
    const dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d ? dt.toISOString().slice(0, 10) : null;
}

/** Publication date from the file name (YYMMDD prefix, e.g. 261120iyakuhinkyoukyu.xlsx → 2026-11-20). */
export function publicationDateOf(url) {
    const m = /\/(\d{2})(\d{2})(\d{2})[^/]*\.xlsx$/i.exec(url ?? '');
    if (!m) return null;
    const d = new Date(Date.UTC(2000 + Number(m[1]), Number(m[2]) - 1, Number(m[3])));
    return d.getUTCMonth() === Number(m[2]) - 1 && d.getUTCDate() === Number(m[3]) ? d.toISOString().slice(0, 10) : null;
}

/** Locate the header row and map each known field to its column; fail clearly if any is missing. */
export function headerColumns(ws) {
    for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
        const values = ws.getRow(r).values;
        const cells = Array.from(values, (v) => compact(cellValue(v))); // row arrays are sparse
        if (!cells.some((c) => c.startsWith(HEADERS.yjCode))) continue;
        const cols = {};
        const missing = [];
        for (const [key, marker] of Object.entries(HEADERS)) {
            const idx = cells.findIndex((c) => c.startsWith(marker));
            if (idx < 0) missing.push(marker);
            else cols[key] = idx;
        }
        // ⑮ and ⑯ share a prefix: ⑯ is the later column.
        cols.outlookNote = cells.findIndex((c, i) => i > cols.outlook && c.startsWith(HEADERS.outlookNote));
        if (cols.outlookNote < 0) missing.push(HEADERS.outlookNote);
        if (missing.length) throw new Error(`MHLW workbook layout changed: missing column(s) ${missing.join(', ')}`);
        return { headerRow: r, cols };
    }
    throw new Error('MHLW workbook layout changed: header row with ⑤YJコード not found');
}

/** Parse the workbook into normalised product rows. */
export async function parseWorkbook(buffer) {
    const wb = new ExcelJS.Workbook();
    try {
        await wb.xlsx.load(buffer);
    } catch {
        throw new Error('The MHLW file is not a readable XLSX workbook');
    }
    const ws = wb.worksheets.find((w) => w.name.includes('供給状況')) ?? wb.worksheets[0];
    if (!ws) throw new Error('The MHLW workbook has no worksheet');
    const { headerRow, cols } = headerColumns(ws);
    const rows = [];
    const where = (r, k) => `sheet "${ws.name}", row ${r}, column ${HEADERS[k]}`;
    for (let r = headerRow + 1; r <= ws.rowCount; r++) {
        const v = ws.getRow(r).values;
        const get = (k) => text(v[cols[k]]);
        const productNameJa = get('productName');
        const yjRaw = get('yjCode');
        if (!yjRaw && !productNameJa && !get('shipment')) continue; // blank line
        const yjCode = yjRaw ? yjRaw.normalize('NFKC').toUpperCase() : null;
        if (!yjCode || !YJ_PATTERN.test(yjCode)) throw new Error(`Missing or malformed YJ code at ${where(r, 'yjCode')}`);
        const shipmentStatusJa = get('shipment');
        if (!shipmentStatusJa) throw new Error(`Missing shipment status at ${where(r, 'shipment')}`);
        const st = shipmentStatusOf(shipmentStatusJa);
        if (!st) throw new Error(`Unknown shipment status label at ${where(r, 'shipment')}; the MHLW format may have changed`);
        const { status, limitedReason } = st;
        const shipmentVolumeJa = get('volume');
        const shipmentVolume = shipmentVolumeOf(shipmentVolumeJa);
        if (shipmentVolume === undefined) throw new Error(`Unknown shipment volume label at ${where(r, 'volume')}; the MHLW format may have changed`);
        const reasonJa = get('reason');
        const outlookJa = get('outlook');
        const nhiRaw = cellValue(v[cols.nhiDate]);
        const basic = get('basicDrug');
        const amount = cellValue(v[cols.volumeAmount]);
        const stable = get('stableSupply');
        rows.push({
            yjCode,
            productNameJa,
            ingredientNameJa: get('ingredient'),
            strengthJa: get('strength'),
            drugCategoryJa: get('drugCategory'),
            therapeuticClassJa: get('therapeuticClass'),
            manufacturerJa: get('manufacturer'),
            productTypeJa: get('productType'),
            isBasicDrug: basic ? (basic.includes('対象外') ? false : basic.includes('対象') ? true : null) : null,
            stableSupplyCategory: stable && /^[ABC]$/.test(stable) ? stable : null,
            nhiListed: typeof nhiRaw === 'string' && nhiRaw.includes('未収載') ? false : excelDate(nhiRaw) ? true : null,
            nhiListedDate: excelDate(nhiRaw),
            shipmentStatus: status,
            limitedReason,
            shipmentStatusJa,
            shipmentStatusUpdatedDate: excelDate(v[cols.shipmentUpdated]),
            reason: reasonOf(reasonJa),
            reasonJa,
            resolutionOutlook: outlookOf(outlookJa),
            resolutionOutlookJa: outlookJa,
            resolutionNoteJa: redactContacts(get('outlookNote')),
            shipmentVolume,
            shipmentVolumeJa,
            volumeImprovementTimingJa: get('volumeTiming'),
            volumeImprovementAmount: typeof amount === 'number' && Number.isFinite(amount) ? amount : null,
            otherInfoUpdatedDate: excelDate(v[cols.otherUpdated]),
            updatedInLatestRelease: compact(cellValue(v[cols.newFlag])).toLowerCase() === 'new',
        });
    }
    if (!rows.length) throw new Error('The MHLW workbook contains no product rows');
    assignKeys(rows);
    return { rows };
}

/**
 * Product key: the YJ code. A YJ code listed more than once is treated as a format change (the run fails).
 */
export function assignKeys(rows) {
    // The YJ code identifies a product. The current list has no duplicate codes; a duplicate would make monitoring
    // ambiguous, so it is treated as a format change rather than guessed around.
    const keys = new Set();
    for (const r of rows) {
        if (keys.has(r.yjCode)) throw new Error(`YJ code ${r.yjCode} appears more than once in the MHLW list; cannot identify products reliably`);
        keys.add(r.yjCode);
        r.productKey = r.yjCode;
    }
    return rows;
}

/** Fields whose change is reported in monitoring mode. */
export function fingerprintOf(r) {
    return JSON.stringify([
        r.productNameJa, r.manufacturerJa, r.stableSupplyCategory, r.nhiListed, r.nhiListedDate, r.shipmentStatusJa, r.shipmentStatusUpdatedDate,
        r.reasonJa, r.resolutionOutlookJa, r.resolutionNoteJa, r.shipmentVolumeJa, r.volumeImprovementTimingJa,
        r.volumeImprovementAmount, r.otherInfoUpdatedDate,
    ]);
}

export const normalizeForSearch = (s) => String(s ?? '').normalize('NFKC').toLowerCase().replace(/\s+/g, '');

export function sanitize(message) {
    return String(message)
        .replace(/(?<![A-Za-z0-9])[A-Za-z]:[\\/][^\s'"`)]*/g, '<path>')
        .replace(/\/(?:home|Users|root|tmp|var|usr)\/[^\s'"`)]*/g, '<path>');
}
