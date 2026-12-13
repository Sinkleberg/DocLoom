// Turn a raw sheet into a canonical statement. Pure: no DOM, no state.
//
// Banks disagree about everything: which row the header sits on (0, 2 or 9 in the files measured),
// what the columns are called, and what order they come in — Refah's "DynamicReport" lists them
// backwards. So nothing is addressed by position; the header is found by scoring, and columns are
// matched by name. A bank nobody has seen before therefore still works.
import { cleanText, parseAmount, parseBankDate, parseTime, isBlankRow } from './normalize.js';

/** Canonical fields, most specific pattern first — «شناسه واریز» must not match «واریز». */
const FIELDS = [
  ['payId', /^شناسه|^transaction\s*id$/i],
  ['track', /پیگیری|^(trace|reference|ref\.?)$/i],
  ['doc', /شماره\s*(سند|سریال)|^سند$|^doc(ument)?(\s*(no|number))?$/i],
  ['sheba', /شبا|^iban$/i],
  ['srcAccount', /(مبدا|مبدأ)|(from|source)\s*account/i],
  ['dstAccount', /مقصد|(to|dest(ination)?)\s*account/i],
  ['account', /شماره\s*(حساب|کارت)|^حساب$|^account(\s*(no\.?|number))?$/i],
  ['cheque', /چک|فیش|^cheque$/i],
  ['branch', /شعبه|^branch$/i],
  ['kind', /نوع\s*تراکنش|^(transaction\s*)?(type|category)$/i],
  ['channel', /کانال|^channel$/i],
  ['note', /یادداشت|^note$/i],
  ['desc2', /^شرح\s*[۲2]$/],
  ['deposit', /^واریز$|بستانکار|^وار$|^(credit|deposit|amount\s*in)$/i],
  ['withdraw', /^برداشت$|بدهکار|^بر$|^(debit|withdrawal|amount\s*out)$/i],
  ['balance', /مانده|موجودی|^(running\s*)?balance$/i],
  ['date', /تاریخ|^(transaction\s*|value\s*)?date$/i],
  ['time', /^زمان$|^ساعت$|^time$/i],
  ['desc', /^شرح$|^توضیحات$|^شرح\s*تراکنش$|^بابت$|^(description|memo|details|narrative)$/i],
  ['n', /^ردیف$|^#$|^شماره$|^(row|no\.?)$/i],
];

/** Columns that make a sheet look like a bank statement at all. */
const SIGNALS = [
  'تاریخ', 'واریز', 'برداشت', 'مانده', 'موجودی', 'شرح', 'توضیحات', 'بدهکار', 'بستانکار',
  'date', 'credit', 'deposit', 'debit', 'withdrawal', 'balance', 'description', 'memo', 'details',
];

const key = (v) => cleanText(v).replace(/‌/g, ' ').replace(/\s+/g, ' ').trim();

export function matchField(header) {
  const h = key(header);
  if (!h) return null;
  for (const [field, re] of FIELDS) if (re.test(h)) return field;
  return null;
}

/**
 * Find the header row by counting how many statement-ish column names it holds.
 * Returns { index, score } with index -1 when the sheet is not a statement.
 */
// Refah's longest preamble puts the header on row 15, so the scan has to reach well past it.
const HEADER_SCAN = 30;

export function findHeaderRow(rows, { scan = HEADER_SCAN, parents } = {}) {
  let best = { index: -1, score: 0 };
  const limit = Math.min(rows.length, scan);
  for (let i = 0; i < limit; i++) {
    const cells = (rows[i] || []).map(key).filter(Boolean);
    if (cells.length < 3) continue;
    const lower = cells.map((c) => c.toLowerCase());
    const score = SIGNALS.filter((s) => lower.some((c) => c.includes(s))).length;
    // Ties keep the first row unless this is a leaf header of that row.
    if (score > best.score || (score === best.score && parents?.get(i)?.has(best.index))) best = { index: i, score };
  }
  return best.score >= 3 ? best : { index: -1, score: best.score };
}

/** header row -> { field: columnIndex } plus the unmapped columns, kept for the "extra columns" list. */
export function mapColumns(headerRow) {
  const map = {};
  const extras = [];
  (headerRow || []).forEach((cell, i) => {
    const label = key(cell);
    if (!label) return;
    const field = matchField(label);
    if (field && map[field] === undefined) map[field] = i;
    else extras.push({ index: i, label });
  });
  return { map, extras };
}

const MONEY_FIELDS = new Set(['deposit', 'withdraw', 'balance']);
const GENERIC_AMOUNT = /^(amount|مبلغ)$/i;
const GENERIC_AMOUNT_GROUP = /^(amounts?|مبلغ|مبالغ)$/i;

function hasDuplicateMoneyColumns(row) {
  const seen = new Set();
  for (const label of row) {
    const field = matchField(label);
    if (!MONEY_FIELDS.has(field)) continue;
    if (seen.has(field)) return true;
    seen.add(field);
  }
  return false;
}

/** Project only eligible header labels into candidate rows. Never fill worksheet cells. */
function statementHeaders(rows, merges) {
  const headers = rows.slice(0, HEADER_SCAN);
  const copied = new Set();
  const parents = new Map();
  const horizontal = new Map();
  const ambiguousRows = new Set();
  const set = (row, col, value) => {
    if (!copied.has(row)) {
      headers[row] = [...(headers[row] || [])];
      copied.add(row);
    }
    headers[row][col] = value;
  };

  for (const { top, left, bottom, right } of merges) {
    if (bottom >= headers.length) continue;
    const anchor = rows[top]?.[left];
    const field = matchField(anchor);
    if (left === right) {
      // Date, description and other row-spanning labels belong alongside the leaf headers.
      if (field && bottom > top && !key(rows[bottom]?.[left])) set(bottom, left, anchor);
      continue;
    }
    if (!horizontal.has(top)) horizontal.set(top, []);
    horizontal.get(top).push({ left, right });

    const childRow = bottom + 1;
    const children = childRow < headers.length ? (rows[childRow] || []).slice(left, right + 1) : [];
    const childFields = children.map(matchField);
    const named = MONEY_FIELDS.has(field);
    const generic = GENERIC_AMOUNT_GROUP.test(key(anchor));
    const hasMoneyChild = childFields.some((child) => MONEY_FIELDS.has(child));
    if (!named && !generic && !hasMoneyChild) continue;

    if (named) {
      const explicit = [];
      const amounts = [];
      children.forEach((label, index) => {
        if (childFields[index] === field) explicit.push(left + index);
        else if (GENERIC_AMOUNT.test(key(label))) amounts.push(left + index);
      });
      const candidates = explicit.length ? explicit : amounts;
      if (candidates.length !== 1) {
        ambiguousRows.add(top);
        ambiguousRows.add(childRow);
      } else if (!explicit.length) {
        set(childRow, candidates[0], anchor);
      }
      // A spanning label describes the group, not the cell underneath its left edge.
      set(top, left, null);
    } else if (!hasMoneyChild || children.some((label) => GENERIC_AMOUNT.test(key(label)))) {
      ambiguousRows.add(top);
      ambiguousRows.add(childRow);
    }
    if (!parents.has(childRow)) parents.set(childRow, new Set());
    parents.get(childRow).add(top);
  }

  for (const [childRow, parentRows] of parents) {
    if (childRow < headers.length) {
      // A named column beside a horizontal group may occupy only the top header row.
      for (const parent of parentRows) {
        const spans = horizontal.get(parent);
        headers[parent]?.forEach((label, col) => {
          const field = matchField(label);
          if (!field || spans.some(({ left, right }) => left <= col && col <= right)) return;
          const leaf = key(headers[childRow]?.[col]);
          const money = MONEY_FIELDS.has(field);
          if (!leaf || (money && GENERIC_AMOUNT.test(leaf))) {
            set(childRow, col, label);
          } else if (money && matchField(leaf) !== field) {
            // A different or unknown label cannot silently replace an explicit money role.
            ambiguousRows.add(childRow);
          }
        });
      }
    }
    if (!ambiguousRows.has(childRow) && !hasDuplicateMoneyColumns(headers[childRow] || [])) continue;
    ambiguousRows.add(childRow);
    for (const parent of parentRows) ambiguousRows.add(parent);
  }
  return { headers, parents, ambiguousRows };
}

const META = [
  ['holder', /نام\s*مشتر[یي]|^نام$|account\s*holder|customer(\s*name)?/i],
  ['account', /شماره\s*حساب|account\s*(no\.?|number)/i],
  ['accountType', /نوع\s*حساب|account\s*type/i],
  ['branch', /شعبه|branch/i],
  ['currency', /نوع\s*ارز|currency/i],
  ['from', /از\s*تار[یي]خ|from\s*date/i],
  ['to', /تا\s*تار[یي]خ|to\s*date/i],
  ['alias', /نام\s*مستعار|alias/i],
];

/**
 * Account details printed above the table. Saderat spreads them over two merged rows and omits
 * the colons ("شماره حساب 0100000000001"); Refah writes "نام مشتري : مجتبی حسنی شماره حساب : …"
 * all in one cell. Both shapes are read here.
 */
export function readMeta(rows, headerIndex) {
  const out = {};
  const seen = new Set();
  const take = (label, value) => {
    // One cell often holds the label, its value and then an unrelated note on the next line
    // ("تا تاریخ : 1405/06/05 \n تعداد 400 گردش آخر"); only the first line is the value.
    const v = String(value ?? '').split('\n')[0].replace(/^[:：\s-]+/, '').trim();
    if (!v || v === '-') return;
    for (const [field, re] of META) {
      if (re.test(label) && !out[field]) { out[field] = v; return; }
    }
  };
  for (let i = 0; i < Math.max(0, headerIndex); i++) {
    for (const cell of rows[i] || []) {
      const text = cleanText(cell);
      if (!text || seen.has(text)) continue;
      seen.add(text);
      // One cell can carry several "label : value" pairs in a row.
      const re = /(نام\s*مشتر[یي]|نام\s*مستعار|شماره\s*حساب|نوع\s*حساب|نوع\s*ارز|از\s*تار[یي]خ|تا\s*تار[یي]خ|شعبه|نام|account\s*holder|customer(?:\s*name)?|account\s*(?:no\.?|number)|account\s*type|currency|from\s*date|to\s*date|branch|alias)\s*:?\s*/gi;
      const hits = [...text.matchAll(re)];
      if (!hits.length) continue;
      hits.forEach((h, k) => {
        const start = h.index + h[0].length;
        const end = k + 1 < hits.length ? hits[k + 1].index : text.length;
        take(h[1], text.slice(start, end));
      });
    }
  }
  return out;
}

const TOTAL_RE = /جمع|مجموع|total/i;

/**
 * parseStatement(rows) -> { ok, reason?, headerIndex, columns, extras, meta, records, dropped }
 * `records` keep their source row index so the UI can point at the original line.
 */
export function parseStatement(rows, { sort = 'asc', merges = [] } = {}) {
  const { headers, parents, ambiguousRows } = merges.length ? statementHeaders(rows, merges) : { headers: rows };
  const header = findHeaderRow(headers, { parents });
  const ambiguous = ambiguousRows?.has(header.index) || (header.index < 0 && ambiguousRows?.size > 0);
  if (ambiguous || header.index < 0) {
    const reason = ambiguous ? 'ambiguous-amount-columns' : 'no-header';
    return { ok: false, reason, headerIndex: header.index, columns: {}, extras: [], meta: {}, records: [], dropped: { blank: 0, total: 0 } };
  }
  const headerRow = headers[header.index] || [];
  const { map, extras } = mapColumns(headerRow);
  const meta = readMeta(rows, header.index);

  const records = [];
  const dropped = { blank: 0, total: 0 };
  for (let i = header.index + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    if (isBlankRow(row)) { dropped.blank++; continue; }
    const at = (field) => (map[field] === undefined ? null : row[map[field]]);
    // A «جمع کل» line is a summary, not a transaction: drop it and recompute instead.
    const looksTotal = TOTAL_RE.test(cleanText(at('desc')) + ' ' + cleanText(row[0]) + ' ' + cleanText(row[1]));
    const date = parseBankDate(at('date'));
    if (looksTotal && !date) { dropped.total++; continue; }

    const rec = {
      source: i,
      date,
      time: parseTime(at('time')),
      deposit: parseAmount(at('deposit')) || 0,
      withdraw: parseAmount(at('withdraw')) || 0,
      balance: parseAmount(at('balance')),
      desc: cleanText(at('desc')),
      desc2: cleanText(at('desc2')),
      doc: cleanText(at('doc')),
      track: cleanText(at('track')),
      branch: cleanText(at('branch')),
      kind: cleanText(at('kind')),
      channel: cleanText(at('channel')),
      note: cleanText(at('note')),
      payId: cleanText(at('payId')),
      cheque: cleanText(at('cheque')),
      sheba: cleanText(at('sheba')),
      account: cleanText(at('account')),
      extra: Object.fromEntries(extras.map((e) => [e.label, cleanText(row[e.index])])),
    };
    // A row with no date and no money in it is noise, not a transaction.
    if (!rec.date && !rec.deposit && !rec.withdraw && rec.balance === null) { dropped.blank++; continue; }
    // So is a placeholder line with no movement and a zero balance, which Keshavarzi emits
    // mid-statement; keeping it makes the running balance look like it jumps to zero and back.
    if (!rec.deposit && !rec.withdraw && rec.balance === 0) { dropped.blank++; continue; }
    records.push(rec);
  }

  // An account number repeated on every single row belongs in the header, not in a column.
  if (map.account !== undefined && records.length > 1) {
    const first = records[0].account;
    if (first && records.every((r) => r.account === first)) {
      if (!meta.account) meta.account = first;
      delete map.account;
      for (const r of records) r.account = '';
    }
  }

  const sourceDir = sourceDirection(records);
  if (sort !== 'none') orderRecords(records, sort, sourceDir);
  return { ok: true, headerIndex: header.index, columns: map, extras, meta, records, dropped, sourceDir };
}

/** Was the file written newest-first? Compared on the first and last row that carry a date. */
export function sourceDirection(records) {
  const dated = records.filter((r) => r.date);
  if (dated.length < 2) return 'asc';
  return dated[0].date.key > dated[dated.length - 1].date.key ? 'desc' : 'asc';
}

/**
 * Order by date then time. Ties matter: a transaction and its fee share a timestamp to the second,
 * so in a newest-first file the fee is listed *before* the transaction it belongs to. Flipping the
 * tiebreaker for such files is what keeps the running balance consistent.
 * Rows without a date keep their original position relative to each other.
 */
export function orderRecords(records, dir = 'asc', sourceDir = null) {
  const sign = dir === 'desc' ? -1 : 1;
  const tie = (sourceDir || sourceDirection(records)) === 'desc' ? -1 : 1;
  const stamp = (r) => (r.date ? r.date.key * 1000000 + timeNum(r.time) : null);
  records.sort((a, b) => {
    const x = stamp(a);
    const y = stamp(b);
    if (x === null || y === null) return a.source - b.source;
    return x === y ? tie * (a.source - b.source) : sign * (x - y);
  });
  return records;
}

const timeNum = (t) => {
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(t || '');
  return m ? +m[1] * 3600 + +m[2] * 60 + (+m[3] || 0) : 0;
};

/** Totals recomputed from the rows we kept — never trusted from the bank's own «جمع کل». */
export function summarize(records) {
  const withDate = records.filter((r) => r.date);
  const deposit = records.reduce((s, r) => s + (r.deposit || 0), 0);
  const withdraw = records.reduce((s, r) => s + (r.withdraw || 0), 0);
  const balances = records.filter((r) => r.balance !== null);
  const first = balances[0];
  const last = balances[balances.length - 1];
  return {
    count: records.length,
    deposit,
    withdraw,
    net: deposit - withdraw,
    opening: first ? first.balance - (first.deposit || 0) + (first.withdraw || 0) : null,
    closing: last ? last.balance : null,
    from: withDate.length ? withDate.reduce((a, r) => (r.date.key < a.date.key ? r : a)).date : null,
    to: withDate.length ? withDate.reduce((a, r) => (r.date.key > a.date.key ? r : a)).date : null,
  };
}

/**
 * Fee lines (کارمزد) are separate transactions in every bank here, which roughly doubles the row
 * count. Merging folds a fee into the transaction it belongs to: same date, same tracking number
 * (or adjacent), and the fee is the smaller of the two.
 */
export function mergeFees(records) {
  const out = [];
  const isFee = (r) => /کارمزد/.test(r.desc) || /کارمزد/.test(r.kind);
  for (const r of records) {
    const prev = out[out.length - 1];
    // Pair on the tracking number when the bank gives one, otherwise on an identical timestamp.
    const sameTxn =
      prev &&
      isFee(r) &&
      !isFee(prev) &&
      r.date && prev.date && r.date.key === prev.date.key &&
      (r.track || prev.track ? r.track === prev.track : !!r.time && r.time === prev.time);
    if (sameTxn) {
      prev.fee = (prev.fee || 0) + r.withdraw + r.deposit;
      prev.withdraw += r.withdraw;
      prev.deposit += r.deposit;
      if (r.balance !== null) prev.balance = r.balance;
      continue;
    }
    out.push({ ...r });
  }
  return out;
}
