import { setTimeout as delay } from 'node:timers/promises';
import { createHash } from 'node:crypto';
import { pushDataWithinLimit } from './charging.js';
import {
    DRUG_CATEGORIES, HOST, YJ_PATTERN, PAGE_URL, SHIPMENT_STATUSES, SOURCE,
    fingerprintOf, normalizeForSearch, parseWorkbook, publicationDateOf, sanitize, workbookLink,
} from './mhlw.js';

const USER_AGENT = 'jp-drug-supply-status-actor/1.0';
const MAX_WAIT_MS = 120000;
const MAX_BYTES = 40 * 1024 * 1024;
const BATCH = 500;
const STATE_STORE = 'jp-drug-supply-status-state';

class InputError extends Error {}

function retryAfterMs(res, now) {
    const h = res.headers.get('retry-after');
    if (!h) return 0;
    if (/^\d+$/.test(h)) return Number(h) * 1000;
    const t = Date.parse(h);
    return Number.isFinite(t) ? Math.max(0, t - now()) : 0;
}

function makeFetcher({ fetchImpl, sleep, log, now, intervalMs }) {
    let first = true;
    return async (url, kind) => {
        if (new URL(url).hostname !== HOST) throw new Error(`Refusing to fetch from unexpected host ${new URL(url).hostname}`);
        let wait = 0;
        for (let attempt = 0; attempt <= 3; attempt++) {
            if (!first) await sleep(Math.max(wait, attempt === 0 ? intervalMs : intervalMs * 2 ** attempt));
            first = false;
            let res;
            let body;
            try {
                res = await fetchImpl(url, { headers: { 'User-Agent': USER_AGENT }, signal: AbortSignal.timeout(90000), redirect: 'error' });
                if (res.ok) {
                    const len = Number(res.headers.get('content-length'));
                    if (Number.isFinite(len) && len > MAX_BYTES) throw new Error(`File too large (${len} bytes)`);
                    body = kind === 'text' ? await res.text() : Buffer.from(await res.arrayBuffer());
                    if (body.length > MAX_BYTES) throw new Error(`File too large (${body.length} bytes)`);
                }
            } catch (err) {
                if (/too large/.test(err.message)) throw err;
                if (attempt === 3) throw new Error(`Network error for ${url}: ${err.message}`);
                log.warning(`Network error for ${url}, retrying`);
                wait = 0;
                continue;
            }
            if (res.ok) return body;
            if (res.status !== 429 && res.status < 500) throw new Error(`HTTP ${res.status} for ${url}`);
            if (attempt === 3) throw new Error(`HTTP ${res.status} for ${url} after retries`);
            wait = retryAfterMs(res, now);
            if (wait > MAX_WAIT_MS) throw new Error(`HTTP ${res.status}; asked to wait ${Math.round(wait / 1000)} s — try again later`);
            log.warning(`HTTP ${res.status} for ${url}, retrying`);
        }
        throw new Error(`Request failed: ${url}`);
    };
}

function readInput(input) {
    const list = (k) => {
        if (input[k] === undefined || input[k] === null) return [];
        if (!Array.isArray(input[k])) throw new InputError(`${k} must be a list.`);
        return input[k].map((x) => String(x).trim()).filter(Boolean);
    };
    const bool = (k, d) => {
        const v = input[k] ?? d;
        if (typeof v !== 'boolean') throw new InputError(`${k} must be true or false.`);
        return v;
    };
    if (input.yjCodes !== undefined && input.yjCodes !== null && !Array.isArray(input.yjCodes)) throw new InputError('yjCodes must be a list.');
    // Validate with the original positions (empty entries are ignored but still counted).
    const yjItems = (input.yjCodes ?? []).map((x, i) => [String(x ?? '').trim().normalize('NFKC').toUpperCase(), i]).filter(([c]) => c);
    const badYj = yjItems.filter(([c]) => !YJ_PATTERN.test(c)).map(([, i]) => i);
    const yjCodes = yjItems.map(([c]) => c);
    if (badYj.length) throw new InputError(`YJ codes are 12 letters/digits (medical gases: X + 5 digits); check yjCodes item(s) ${badYj.slice(0, 5).map((i) => i + 1).join(', ')}.`);
    if (yjCodes.length > 2000) throw new InputError('yjCodes may contain at most 2000 codes.');
    const keywords = list('keywords').map(normalizeForSearch).filter(Boolean);
    const shipmentStatuses = list('shipmentStatuses');
    const badS = shipmentStatuses.filter((s) => !SHIPMENT_STATUSES.includes(s));
    if (badS.length) throw new InputError(`shipmentStatuses may contain ${SHIPMENT_STATUSES.join(', ')}.`);
    const drugCategories = list('drugCategories');
    const badC = drugCategories.filter((c) => !Object.hasOwn(DRUG_CATEGORIES, c));
    if (badC.length) throw new InputError(`drugCategories may contain ${Object.keys(DRUG_CATEGORIES).join(', ')}.`);
    const onlyUpdatedInLatest = bool('onlyUpdatedInLatest', false);
    const onlyNew = bool('onlyNew', false);
    if (onlyNew && onlyUpdatedInLatest) throw new InputError('Use either onlyNew (compare with your previous run) or onlyUpdatedInLatest (MHLW "New" flag), not both.');
    const maxItems = input.maxItems ?? 1000;
    if (!Number.isInteger(maxItems) || maxItems < 1 || maxItems > 50000) throw new InputError('maxItems must be an integer from 1 to 50000.');
    const stateKey = input.stateKey === undefined || input.stateKey === null || input.stateKey === '' ? 'default' : input.stateKey;
    if (typeof stateKey !== 'string' || !/^[a-zA-Z0-9_-]{1,50}$/.test(stateKey)) throw new InputError('stateKey may only contain letters, digits, "-" and "_" (max 50).');
    return { yjCodes, keywords, shipmentStatuses, drugCategories, onlyUpdatedInLatest, onlyNew, maxItems, stateKey };
}

const hashOf = (s) => createHash('sha1').update(s).digest('hex').slice(0, 16);

export async function run({ actor, log, fetchImpl = fetch, sleep = delay, now = Date.now, intervalMs = 2000 }) {
    await actor.init();
    try {
        const opts = readInput((await actor.getInput()) ?? {});
        const get = makeFetcher({ fetchImpl, sleep, log, now, intervalMs });
        const fileUrl = workbookLink(await get(PAGE_URL, 'text'));
        if (!fileUrl) throw new Error('The supply-status workbook link was not found on the MHLW page (layout changed?).');
        const { rows } = await parseWorkbook(await get(fileUrl, 'binary'));
        const publicationDate = publicationDateOf(fileUrl);
        const yjSet = new Set(opts.yjCodes);
        const categoryJa = opts.drugCategories.map((c) => DRUG_CATEGORIES[c]);

        // Scope (which products are watched) vs. status filter (which products are reported).
        const inScope = (r) => (!yjSet.size || yjSet.has(r.yjCode))
            && (!opts.keywords.length || opts.keywords.some((k) => normalizeForSearch(`${r.ingredientNameJa} ${r.productNameJa}`).includes(k)))
            && (!categoryJa.length || categoryJa.some((c) => r.drugCategoryJa?.includes(c)));
        const statusOk = (r) => !opts.shipmentStatuses.length || opts.shipmentStatuses.includes(r.shipmentStatus);
        const scoped = rows.filter(inScope);
        const listedYj = new Set(rows.map((r) => r.yjCode));
        const notFound = opts.yjCodes.filter((c) => !listedYj.has(c));
        if (notFound.length) log.warning(`${notFound.length} YJ code(s) are not in the current MHLW list: ${notFound.slice(0, 10).join(', ')}`);

        const store = opts.onlyNew ? await actor.openKeyValueStore(STATE_STORE) : null;
        const stateName = `products-${opts.stateKey}`;
        const state = opts.onlyNew ? ((await store.getValue(stateName)) ?? {}) : {};
        const out = [];
        const pending = []; // [key, stateValue] saved once the row (if any) is stored
        let truncated = false;
        for (const r of scoped) {
            const key = r.productKey;
            let extra = {};
            if (opts.onlyNew) {
                const h = hashOf(fingerprintOf(r));
                const prev = state[key];
                const value = [h, r.shipmentStatusJa, r.shipmentVolumeJa];
                if (prev && prev[0] === h) continue;
                if (!prev && !statusOk(r)) { pending.push({ key, value, idx: -1 }); continue; }
                // Changes of watched products are always reported (e.g. back to normal shipment), whatever the status filter.
                extra = prev
                    ? { changeType: 'changed', previousShipmentStatusJa: prev[1] ?? null, previousShipmentVolumeJa: prev[2] ?? null }
                    : { changeType: 'new' };
                if (out.length >= opts.maxItems) { truncated = true; continue; }
                const row = { ...r, ...extra, publicationDate, sourceFileUrl: fileUrl, source: SOURCE };
                pending.push({ key, value, idx: out.length });
                out.push(row);
            } else {
                if (!statusOk(r) || (opts.onlyUpdatedInLatest && !r.updatedInLatestRelease)) continue;
                if (out.length >= opts.maxItems) { truncated = true; break; }
                out.push({ ...r, publicationDate, sourceFileUrl: fileUrl, source: SOURCE });
            }
        }
        for (const row of out) delete row.productKey;

        // Push in batches; with pay-per-event pricing pushData may store fewer items once the user's spending limit is
        // reached. Only stored rows count as output and as seen in monitoring mode.
        let pushed = 0;
        let limitReached = false;
        // Baseline products (filtered out by status on first sight) are recorded up front; reported rows are
        // checkpointed after each batch, only as far as pushData confirmed they were stored.
        const byIdx = new Map(pending.filter((p) => p.idx >= 0).map((p) => [p.idx, p]));
        if (opts.onlyNew) {
            for (const p of pending) if (p.idx < 0) state[p.key] = p.value;
            await store.setValue(stateName, state);
        }
        for (let i = 0; i < out.length; i += BATCH) {
            const batch = out.slice(i, i + BATCH);
            const res = await pushDataWithinLimit(actor, batch);
            let stored = batch.length;
            if (res?.eventChargeLimitReached) {
                limitReached = true;
                if (Number.isInteger(res.chargedCount)) stored = Math.min(res.chargedCount, batch.length);
            }
            if (opts.onlyNew && stored) {
                for (let j = i; j < i + stored; j++) { const p = byIdx.get(j); state[p.key] = p.value; }
                await store.setValue(stateName, state);
            }
            pushed += stored;
            if (limitReached) break;
        }
        const unsaved = out.length - pushed;
        const incomplete = truncated || unsaved > 0;
        const stopReason = unsaved > 0 ? 'spendingLimit' : truncated ? 'maxItems' : null;
        if (stopReason === 'spendingLimit') log.warning(`Spending limit reached: ${out.length - pushed} row(s) were not saved${opts.onlyNew ? ' and will be reported by the next run' : ''}.`);
        else if (truncated) log.warning(`Stopped at maxItems (${opts.maxItems}). Narrow the filters or raise maxItems${opts.onlyNew ? '; the rest will be reported by the next run' : ''}.`);
        else if (limitReached) log.info('All rows were saved; your spending limit has now been reached.');
        await actor.setValue('RUN_SUMMARY', {
            publicationDate, sourceFileUrl: fileUrl, productsInFile: rows.length, productsInScope: scoped.length,
            pushed, incomplete, stopReason, spendingLimitReached: limitReached, yjCodesNotFound: notFound,
        });
        log.info(`Done. ${rows.length} products in the MHLW list (published ${publicationDate ?? 'unknown'}); pushed ${pushed} rows.`);
        await actor.exit();
    } catch (err) {
        const msg = sanitize(err.message);
        log.error(err instanceof InputError ? `Invalid input: ${msg}` : msg);
        await actor.fail(msg);
    }
}
