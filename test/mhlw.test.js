import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import ExcelJS from 'exceljs';
import {
    excelDate, fingerprintOf, outlookOf, parseWorkbook, publicationDateOf, reasonOf, redactContacts, sanitize,
    shipmentStatusOf, shipmentVolumeOf, text, workbookLink,
} from '../src/mhlw.js';
import { run } from '../src/run.js';

const XLSX = readFileSync(new URL('./fixtures/supply.xlsx', import.meta.url));
const PAGE = '<html><body><p>・掲載されている最新のファイル</p><a href="/content/10800000/261120iyakuhinkyoukyu.xlsx">医療用医薬品供給状況（令和８年11月20日現在）</a></body></html>';

test('helpers: placeholders, dates, status maps, contacts', () => {
    assert.equal(text('７．－'), null);
    assert.equal(text('エ. －'), null);
    assert.equal(text(' ウ. 未定 '), 'ウ. 未定');
    assert.equal(excelDate(45674), '2025-01-17');
    assert.equal(excelDate('薬価基準未収載'), null);
    assert.equal(excelDate(0), null);
    assert.equal(excelDate(19315), '1952-11-17');
    assert.deepEqual(shipmentStatusOf('②限定出荷（自社の事情）'), { status: 'limited', limitedReason: 'own_circumstances' });
    assert.deepEqual(shipmentStatusOf('③限定出荷（他社品の影響）'), { status: 'limited', limitedReason: 'other_products_impact' });
    assert.equal(shipmentStatusOf('⑤供給停止').status, 'suspended');
    assert.equal(shipmentStatusOf('⑥何か新しい区分'), undefined);
    assert.equal(shipmentStatusOf('⑥通常出荷に移行予定'), undefined);
    assert.equal(shipmentVolumeOf('E．新区分'), undefined);
    assert.equal(shipmentVolumeOf('Aプラス．出荷量増加'), 'increased');
    assert.equal(shipmentVolumeOf('C．出荷停止'), 'stopped');
    assert.equal(reasonOf('３．製造トラブル（製造委託を含む）'), 'manufacturing_problem');
    assert.equal(outlookOf('ア. あり'), 'expected');
    assert.equal(redactContacts('解除見込み 2027年2月頃 問合せ info@example.co.jp 03-1234-5678'), '解除見込み 2027年2月頃 問合せ [email removed] [phone removed]');
    assert.equal(redactContacts('２０２７年２月頃'), '２０２７年２月頃');
    assert.equal(publicationDateOf('https://www.mhlw.go.jp/content/10800000/261120iyakuhinkyoukyu.xlsx'), '2026-11-20');
    assert.equal(publicationDateOf('https://www.mhlw.go.jp/content/x/iyakuhinkyoukyu.xlsx'), null);
    assert.equal(workbookLink(PAGE), 'https://www.mhlw.go.jp/content/10800000/261120iyakuhinkyoukyu.xlsx');
    assert.equal(workbookLink('<a href="/x.pdf">x</a>'), null);
    assert.throws(() => workbookLink('<a href="https://evil.example/261120iyakuhinkyoukyu.xlsx">x</a>'), /Unexpected workbook host/);
    const p = ['C:', 'Us' + 'ers', 'someone', 'x.js'].join('\\');
    assert.equal(sanitize(`failed at ${p}`), 'failed at <path>');
});

test('parseWorkbook: real rows normalised', async () => {
    const { rows } = await parseWorkbook(XLSX);
    assert.equal(rows.length, 12);
    const rota = rows.find((r) => r.yjCode === '631301AS1024');
    assert.equal(rota.productNameJa, 'ロタテック内用液');
    assert.equal(rota.nhiListed, false);
    assert.equal(rota.nhiListedDate, null);
    assert.equal(rota.shipmentStatus, 'normal');
    assert.equal(rota.reasonJa, null);
    assert.equal(rota.stableSupplyCategory, 'C');
    assert.equal(rota.isBasicDrug, false);
    const pola = rows.find((r) => r.yjCode === '4419002B1033');
    assert.equal(pola.shipmentStatus, 'limited');
    assert.equal(pola.limitedReason, 'own_circumstances');
    assert.equal(pola.shipmentStatusUpdatedDate, '2026-08-26');
    assert.equal(pola.reason, 'other');
    assert.equal(pola.resolutionOutlook, 'undecided');
    assert.equal(pola.shipmentVolume, 'decreased');
    assert.equal(pola.nhiListed, true);
    assert.ok(rows.some((r) => r.shipmentStatus === 'suspended'));
    assert.ok(rows.some((r) => r.updatedInLatestRelease));
    assert.ok(rows.some((r) => r.resolutionNoteJa));
    for (const r of rows) assert.match(r.yjCode, /^[0-9A-Z]{12}$/);
});

test('parseWorkbook: layout change and garbage fail clearly', async () => {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(XLSX);
    wb.worksheets[0].getRow(2).getCell(12).value = '出荷状況';
    await assert.rejects(parseWorkbook(Buffer.from(await wb.xlsx.writeBuffer())), /missing column\(s\) ⑫/);
    await assert.rejects(parseWorkbook(Buffer.from('not a workbook')), /not a readable XLSX/);
});

// ---- run() with fakes ----
function fakeActor(input, kv = new Map()) {
    const records = [];
    const values = {};
    const lifecycle = [];
    return {
        records, values, lifecycle, kv,
        chargeLimit: Infinity,
        init: async () => lifecycle.push('init'),
        getInput: async () => input,
        async pushData(items) {
            const arr = Array.isArray(items) ? items : [items];
            const room = Math.max(0, this.chargeLimit - records.length);
            const take = arr.slice(0, room);
            records.push(...take);
            return take.length < arr.length ? { eventChargeLimitReached: true, chargedCount: take.length } : { eventChargeLimitReached: false, chargedCount: take.length };
        },
        setValue: async (k, v) => { values[k] = v; },
        openKeyValueStore: async () => ({ getValue: async (k) => structuredClone(kv.get(k) ?? null), setValue: async (k, v) => kv.set(k, structuredClone(v)) }),
        exit: async () => lifecycle.push('exit'),
        fail: async (m) => lifecycle.push('fail', m),
    };
}
const ok = (body) => ({ ok: true, status: 200, headers: new Headers(), text: async () => body, arrayBuffer: async () => body.buffer.slice(body.byteOffset, body.byteOffset + body.byteLength) });
const log = { info() {}, warning() {}, error() {} };
function fetcher(xlsx = XLSX, calls = []) {
    return async (url) => { calls.push(url); return url.endsWith('.xlsx') ? ok(xlsx) : ok(PAGE); };
}
async function exec(input, { actor = fakeActor(input), fetchImpl = fetcher() } = {}) {
    await run({ actor, log, fetchImpl, sleep: async () => {}, intervalMs: 0 });
    return actor;
}

test('run: yjCodes lookup with source fields', async () => {
    const a = await exec({ yjCodes: ['4419002B1033', '631301AS1024', '999999999999'] });
    assert.deepEqual(a.lifecycle, ['init', 'exit']);
    assert.equal(a.records.length, 2);
    assert.equal(a.records[0].publicationDate, '2026-11-20');
    assert.match(a.records[0].source, /PDL1\.0/);
    assert.deepEqual(a.values.RUN_SUMMARY.yjCodesNotFound, ['999999999999']);
});

test('run: status, category, keyword (width-insensitive) and New filters', async () => {
    const lim = await exec({ shipmentStatuses: ['limited', 'suspended'] });
    assert.ok(lim.records.length >= 6 && lim.records.every((r) => r.shipmentStatus !== 'normal'));
    const kw = await exec({ keywords: ['d-クロルフェニラミン'] });
    assert.ok(kw.records.length >= 1 && kw.records.every((r) => r.ingredientNameJa.includes('クロルフェニラミン')));
    const inj = await exec({ drugCategories: ['injection'] });
    assert.ok(inj.records.every((r) => r.drugCategoryJa.includes('注射薬')));
    const fresh = await exec({ onlyUpdatedInLatest: true });
    assert.ok(fresh.records.length >= 1 && fresh.records.every((r) => r.updatedInLatestRelease));
    const capped = await exec({ maxItems: 3 });
    assert.equal(capped.records.length, 3);
    assert.equal(capped.values.RUN_SUMMARY.stopReason, 'maxItems');
});

test('run: bad input and missing link fail clearly', async () => {
    assert.match((await exec({ yjCodes: ['123'] })).lifecycle[2], /YJ codes/);
    assert.match((await exec({ shipmentStatuses: ['out'] })).lifecycle[2], /shipmentStatuses/);
    assert.match((await exec({ onlyNew: true, onlyUpdatedInLatest: true })).lifecycle[2], /either onlyNew/);
    const noLink = await exec({}, { fetchImpl: async () => ok('<html>moved</html>') });
    assert.match(noLink.lifecycle[2], /workbook link was not found/);
});

test('run: retries 503 then succeeds', async () => {
    let n = 0;
    const flaky = async (url) => (n++ === 0 ? { ok: false, status: 503, headers: new Headers() } : fetcher()(url));
    const a = await exec({ yjCodes: ['4419002B1033'] }, { fetchImpl: flaky });
    assert.equal(a.records.length, 1);
});

async function modified(mutate) {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(XLSX);
    mutate(wb.worksheets[0]);
    return Buffer.from(await wb.xlsx.writeBuffer());
}

test('monitoring: baseline, no repeats, recovery reported despite status filter', async () => {
    const kv = new Map();
    const input = { onlyNew: true, shipmentStatuses: ['limited', 'suspended'], stateKey: 'w' };
    const first = await exec(input, { actor: fakeActor(input, kv) });
    assert.ok(first.records.length >= 6);
    assert.ok(first.records.every((r) => r.changeType === 'new' && r.shipmentStatus !== 'normal'));
    assert.equal(Object.keys(kv.get('products-w')).length, 12, 'normal products are recorded as baseline');
    const second = await exec(input, { actor: fakeActor(input, kv) });
    assert.equal(second.records.length, 0);
    // ポララミン散 returns to normal shipment; another (normal) product becomes suspended.
    const xlsx = await modified((ws) => {
        ws.getRow(4).getCell(12).value = '①通常出荷';
        ws.getRow(3).getCell(12).value = '⑤供給停止';
    });
    const third = await exec(input, { actor: fakeActor(input, kv), fetchImpl: fetcher(xlsx) });
    const byYj = Object.fromEntries(third.records.map((r) => [r.yjCode, r]));
    assert.equal(third.records.length, 2);
    assert.equal(byYj['4419002B1033'].changeType, 'changed');
    assert.equal(byYj['4419002B1033'].shipmentStatus, 'normal');
    assert.equal(byYj['4419002B1033'].previousShipmentStatusJa, '②限定出荷（自社の事情）');
    assert.equal(byYj['631301AS1024'].previousShipmentStatusJa, '①通常出荷');
});

test('monitoring: spending limit and maxItems keep unsaved rows for the next run', async () => {
    const kv = new Map();
    const input = { onlyNew: true, stateKey: 'p' };
    const a = fakeActor(input, kv);
    a.chargeLimit = 5;
    await exec(input, { actor: a });
    assert.equal(a.records.length, 5);
    assert.equal(a.values.RUN_SUMMARY.stopReason, 'spendingLimit');
    assert.equal(Object.keys(kv.get('products-p')).length, 5);
    const b = await exec({ ...input, maxItems: 4 }, { actor: fakeActor({ ...input, maxItems: 4 }, kv) });
    assert.equal(b.records.length, 4);
    assert.equal(b.values.RUN_SUMMARY.incomplete, true);
    const c = await exec(input, { actor: fakeActor(input, kv) });
    assert.equal(c.records.length, 3);
    const all = new Set([...a.records, ...b.records, ...c.records].map((r) => r.yjCode));
    assert.equal(all.size, 12);
});

test('fingerprint ignores the New flag', async () => {
    const { rows } = await parseWorkbook(XLSX);
    assert.equal(fingerprintOf({ ...rows[0], updatedInLatestRelease: true }), fingerprintOf({ ...rows[0], updatedInLatestRelease: false }));
});

test('review round 1: strict labels and codes, current file, checkpoints, duplicate YJ, contacts', async () => {
    // Unknown status / missing YJ code fail with location.
    const badStatus = await modified((ws) => { ws.getRow(4).getCell(12).value = '⑥通常出荷に移行予定'; });
    await assert.rejects(parseWorkbook(badStatus), /Unknown shipment status label at sheet "供給状況一覧表", row 4, column ⑫/);
    const noYj = await modified((ws) => { ws.getRow(5).getCell(5).value = null; });
    await assert.rejects(parseWorkbook(noYj), /Missing or malformed YJ code at sheet "供給状況一覧表", row 5/);
    const r = await exec({ yjCodes: ['4419002B1033'] }, { fetchImpl: fetcher(badStatus) });
    assert.match(r.lifecycle[2], /Unknown shipment status/);
    assert.equal(r.records.length, 0);
    // Newest file is chosen by date, whatever the link order; ambiguous dates fail.
    const lnk = (f, d) => `<a href="/content/10800000/${f}iyakuhinkyoukyu.xlsx">医療用医薬品供給状況（令和８年${d}日現在）</a>`;
    const two = lnk('261001', '10月１') + lnk('261120', '11月20');
    assert.match(workbookLink(two), /261120/);
    assert.match(workbookLink(lnk('261120', '11月20') + lnk('261001', '10月１')), /261120/);
    assert.throws(() => workbookLink(lnk('261120', '11月20') + lnk('261120', '11月20').replace('iyakuhinkyoukyu', 'iyakuhinkyoukyu_2')), /Several supply-status workbooks/);
    assert.throws(() => workbookLink('<a href="/c/iyakuhinkyoukyu.xlsx">一覧</a>'), /No supply-status workbook link with an "as of" date/);
    // Checkpoint: a failing second batch keeps the first batch as seen.
    const big = await modified((ws) => {
        const base = ws.getRow(3).values;
        for (let i = 0; i < 600; i++) ws.getRow(15 + i).values = base.map((v, c) => (c === 5 ? `9${String(i).padStart(11, '0')}` : v));
    });
    const kv = new Map();
    const input = { onlyNew: true, stateKey: 'cp', maxItems: 5000 };
    const a = fakeActor(input, kv);
    let calls = 0;
    const push = a.pushData.bind(a);
    a.pushData = async (items) => { if (++calls === 2) throw new Error('storage outage'); return push(items); };
    await exec(input, { actor: a, fetchImpl: fetcher(big) });
    assert.equal(a.lifecycle[1], 'fail');
    assert.equal(Object.keys(kv.get('products-cp')).length, 500);
    const b = await exec(input, { actor: fakeActor(input, kv), fetchImpl: fetcher(big) });
    assert.equal(b.records.length, 112, 'only the rows not saved before are reported');
    // Duplicate YJ codes: keys do not depend on row order.
    const dup = (swap) => modified((ws) => {
        const r3 = ws.getRow(3).values; const r4 = ws.getRow(4).values;
        const twin = r4.map((v, c) => (c === 5 ? r3[5] : v));
        ws.getRow(3).values = swap ? twin : r3; ws.getRow(4).values = swap ? r3 : twin;
    });
    await assert.rejects(parseWorkbook(await dup(false)), /appears more than once/);
    await assert.rejects(parseWorkbook(await dup(true)), /appears more than once/);
    // Full-width contacts, and invalid input is reported by position.
    assert.equal(redactContacts('問合せ ｉｎｆｏ＠ｅｘａｍｐｌｅ．ｊｐ ０３－１２３４－５６７８'), '問合せ [email removed] [phone removed]');
    const bad = await exec({ yjCodes: ['4419002B1033', 'secret-value'] });
    assert.match(bad.lifecycle[2], /item\(s\) 2/);
    assert.ok(!bad.lifecycle[2].includes('secret-value'));
    // Codes filtered out by keyword are not reported as missing from the list.
    const kw = await exec({ yjCodes: ['4419002B1033'], keywords: ['ロタ'] });
    assert.deepEqual(kw.values.RUN_SUMMARY.yjCodesNotFound, []);
});

test('medical gas codes (X + 5 digits) are valid YJ codes', async () => {
    const gas = await modified((ws) => { ws.getRow(5).getCell(5).value = 'X00110'; });
    const { rows } = await parseWorkbook(gas);
    assert.ok(rows.some((r) => r.yjCode === 'X00110'));
    assert.deepEqual((await exec({ yjCodes: ['X00110'] }, { fetchImpl: fetcher(gas) })).lifecycle, ['init', 'exit']);
});

test('review round 2: empty status, label vs file date, stable keys, in-place redaction, input positions', async () => {
    const empty = await modified((ws) => { ws.getRow(4).getCell(12).value = null; });
    await assert.rejects(parseWorkbook(empty), /Missing shipment status at sheet "供給状況一覧表", row 4/);
    const dash = await modified((ws) => { ws.getRow(4).getCell(12).value = '－'; });
    await assert.rejects(parseWorkbook(dash), /Missing shipment status/);
    // A reference/old link with a newer file-name date is not chosen; label and file-name dates must agree.
    const cur = '<a href="/content/10800000/261120iyakuhinkyoukyu.xlsx">医療用医薬品供給状況（令和８年11月20日現在）</a>';
    const ref = '<a href="/content/10800000/261201iyakuhinkyoukyu.xlsx">参考資料・旧版</a>';
    assert.match(workbookLink(ref + cur), /261120/);
    assert.throws(() => workbookLink('<a href="/content/10800000/261121iyakuhinkyoukyu.xlsx">医療用医薬品供給状況（令和８年11月20日現在）</a>'), /file name says 2026-11-21/);
    // Keys do not depend on how many rows share... nothing: the key is the YJ code.
    const { rows } = await parseWorkbook(XLSX);
    assert.ok(rows.every((r) => r.productKey === r.yjCode));
    // Only the contact itself is replaced; surrounding full-width text is untouched.
    assert.equal(redactContacts('２月頃 Ａ社 ＋８１ (０)３－１２３４－５６７８'), '２月頃 Ａ社 [phone removed]');
    assert.equal(redactContacts('連絡先 ０３ー１２３４ー５６７８ まで'), '連絡先 [phone removed] まで');
    assert.equal(redactContacts('２０２７年２月頃'), '２０２７年２月頃');
    // Input positions and stateKey type.
    assert.match((await exec({ yjCodes: ['', 'invalid'] })).lifecycle[2], /item\(s\) 2/);
    assert.match((await exec({ stateKey: false })).lifecycle[2], /stateKey/);
});

test('review round 3: old NHI dates, file-name date required, phone boundaries', async () => {
    const old = await modified((ws) => { ws.getRow(4).getCell(11).value = 19315; });
    const r = (await parseWorkbook(old)).rows.find((x) => x.yjCode === '4419002B1033');
    assert.equal(r.nhiListedDate, '1952-11-17');
    assert.equal(r.nhiListed, true);
    const lab = '医療用医薬品供給状況（令和８年11月20日現在）';
    assert.throws(() => workbookLink(`<a href="/content/10800000/iyakuhinkyoukyu.xlsx">${lab}</a>`), /no valid YYMMDD date/);
    assert.throws(() => workbookLink(`<a href="/content/10800000/261132iyakuhinkyoukyu.xlsx">${lab}</a>`), /no valid YYMMDD date/);
    assert.equal(redactContacts('電話 03-1234-\n5678 まで'), '電話 [phone removed] まで');
    assert.equal(redactContacts('03-1234-5678 06-9876-5432'), '[phone removed] [phone removed]');
    assert.equal(redactContacts('03-1234-5678 2月頃'), '[phone removed] 2月頃');
    assert.equal(redactContacts('携帯 090-1234-5678'), '携帯 [phone removed]');
    assert.equal(redactContacts('+81 (0)3-1234-5678'), '[phone removed]');
    assert.equal(redactContacts('2027年11月、出荷再開予定（0.5%製剤）'), '2027年11月、出荷再開予定（0.5%製剤）');
});

test('prechecks the dataset item budget and allows non-PPE output', async () => {
    for (const [isPayPerEvent, budget] of [[true, 1], [true, 0], [false, 0]]) {
        const configureActor = (actor, records) => {
            actor.getChargingManager = () => ({
                getPricingInfo: () => ({ isPayPerEvent }),
                calculateMaxEventChargeCountWithinLimit(event) {
                    assert.equal(event, 'apify-default-dataset-item');
                    return budget - records.length;
                },
            });
        };
        const input = { yjCodes: ['4419002B1033', '631301AS1024'] };
        const actor = fakeActor(input);
        configureActor(actor, actor.records);
        await exec(input, { actor });
        assert.deepEqual(actor.lifecycle, ['init', 'exit']);
        assert.equal(actor.records.length, isPayPerEvent ? budget : 2);
        assert.equal(actor.values.RUN_SUMMARY.pushed, actor.records.length);
        assert.equal(actor.values.RUN_SUMMARY.stopReason, isPayPerEvent ? 'spendingLimit' : null);
    }
});
