#!/usr/bin/env node
/**
 * einvoice-ledger-cli.mjs — Zero-dependency Node.js 22+ China digital e-invoice XML ledger CLI.
 * Parses STA <EInvoice> & legacy <FP>/<Invoice> XML files, sums in exact BigInt cents (分),
 * blocks batch & historical duplicate invoice IDs, checks buyer name/tax ID, and exports
 * Excel-safe UTF-8 BOM CSV ledgers with 20-digit scientific-notation & formula-injection guards.
 * Zero-upload browser sandbox (CSP connect-src 'none'): https://xiaofuqi.me/invoice/
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import assert from 'node:assert/strict';

const UTF8_BOM = '\uFEFF';
const FORMULA_RE = /^[=+\-@\t\r]/;
const NUM_RE = /^-?\d+(?:\.\d+)?$/;
const EXCEL_ID_RE = /^[A-Za-z0-9-]+$/;

function decodeEntities(s) {
  return String(s || '')
    .replace(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;|&#39;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => { const c = parseInt(h, 16); return c > 0 && c <= 0x10ffff ? String.fromCodePoint(c) : ''; })
    .replace(/&#(\d+);/g, (_, d) => { const c = parseInt(d, 10); return c > 0 && c <= 0x10ffff ? String.fromCodePoint(c) : ''; })
    .replace(/&amp;/g, '&');
}

const escRe = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
const stripComments = (x) => String(x || '').replace(/<!--[\s\S]*?-->/g, '');

function assertWellFormedXmlTags(xmlNoComments) {
  const scrubbed = String(xmlNoComments || '').replace(/<!\[CDATA\[[\s\S]*?\]\]>/g, '').replace(/<\?[\s\S]*?\?>/g, '').replace(/<!DOCTYPE[^>]*>/gi, '');
  const stack = [];
  let rootSeen = false;
  const re = /<\/?([A-Za-z_][A-Za-z0-9_.:-]*)(?:\s[^<>]*?)?(\/?)>/g;
  let m;
  while ((m = re.exec(scrubbed)) !== null) {
    if (m[0].startsWith('</')) {
      if (!stack.length || stack[stack.length - 1] !== m[1]) throw new Error(`Malformed XML near </${m[1]}>.`);
      stack.pop();
    } else {
      rootSeen = true;
      if (m[2] !== '/') stack.push(m[1]);
    }
  }
  if (!rootSeen || stack.length) throw new Error(`Unclosed XML element <${stack[stack.length - 1] || 'root'}> (truncated XML).`);
}

function getAllBlocks(xml, tag) {
  const re = new RegExp(`<(?:[A-Za-z0-9_.-]+:)?${escRe(tag)}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[A-Za-z0-9_.-]+:)?${escRe(tag)}>`, 'gi');
  const out = [];
  let m;
  while ((m = re.exec(xml)) !== null) out.push(m[1]);
  return out;
}

function getFirstBlock(xml, tags) {
  for (const t of tags) {
    const m = new RegExp(`<(?:[A-Za-z0-9_.-]+:)?${escRe(t)}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[A-Za-z0-9_.-]+:)?${escRe(t)}>`, 'i').exec(xml);
    if (m) return m[1];
  }
  return '';
}

function getFirstText(xml, tags) {
  for (const t of tags) {
    const m = new RegExp(`<(?:[A-Za-z0-9_.-]+:)?${escRe(t)}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[A-Za-z0-9_.-]+:)?${escRe(t)}>`, 'i').exec(xml);
    if (m) {
      const v = decodeEntities(m[1]).replace(/\s+/g, ' ').trim();
      if (v !== '') return v;
    }
  }
  return '';
}

function decodeBufferAuto(buf) {
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return new TextDecoder('utf-8').decode(buf.subarray(3));
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf.subarray(2));
  if (buf.length >= 2 && buf[0] === 0xfe && buf[1] === 0xff) return new TextDecoder('utf-16be').decode(buf.subarray(2));
  const head = buf.subarray(0, Math.min(buf.length, 256)).toString('ascii');
  const enc = (/encoding\s*=\s*["']([^"']+)["']/i.exec(head)?.[1] || '').trim().toLowerCase();
  if (enc === 'gbk' || enc === 'gb2312' || enc === 'gb18030') return new TextDecoder('gb18030', { fatal: true }).decode(buf);
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf);
  } catch (utf8Err) {
    void utf8Err;
    return new TextDecoder('gb18030', { fatal: true }).decode(buf);
  }
}

function parseYuanToCents(raw) {
  const s = String(raw ?? '').trim().replace(/[¥￥,\s]/g, '');
  if (!s) return null;
  const m = /^([+-])?(\d+)(?:\.(\d+))?$/.exec(s);
  if (!m) return null;
  const sign = m[1] === '-' ? -1n : 1n;
  const frac = ((m[3] || '') + '000').slice(0, 3);
  let c = BigInt(m[2]) * 100n + BigInt(frac.slice(0, 2));
  if (Number(frac[2]) >= 5) c += 1n;
  return c === 0n ? 0n : sign * c;
}

function formatCents(c) {
  const v = BigInt(c ?? 0n);
  const abs = v < 0n ? -v : v;
  return `${v < 0n ? '-' : ''}${abs / 100n}.${String(abs % 100n).padStart(2, '0')}`;
}

const normName = (s) => String(s || '').replace(/\s+/g, '').replace(/（/g, '(').replace(/）/g, ')').trim();
const normTax = (s) => String(s || '').replace(/\s+/g, '').toUpperCase();
const makeKey = (code, num) => { const c = normTax(code), n = normTax(num); return !n ? '' : (c ? `${c}-${n}` : n); };

function normDate(raw) {
  const s = String(raw || '').trim();
  let m = /^(\d{4})年(\d{1,2})月(\d{1,2})日/.exec(s) || /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/.exec(s);
  if (m) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  m = /^(\d{4})(\d{2})(\d{2})/.exec(s);
  return m ? `${m[1]}-${m[2]}-${m[3]}` : s;
}

function fmtRate(raw) {
  const s = String(raw || '').trim();
  if (!s || s.endsWith('%')) return s;
  const n = Number(s);
  if (!Number.isFinite(n)) return s;
  return n >= 0 && n < 1 ? `${Number((n * 100).toFixed(4))}%` : `${s}%`;
}

function parseInvoiceXml(xmlRaw, filePath) {
  const xml = stripComments(xmlRaw);
  assertWellFormedXmlTags(xml);
  const isEInv = /<(?:[A-Za-z0-9_.-]+:)?EInvoice(?:\s|>)/i.test(xml);
  const isLeg = /<(?:[A-Za-z0-9_.-]+:)?(?:FP|Invoice|REQUEST_FPKJ|Kp|business|TaxDoc)(?:\s|>)/i.test(xml);
  if (!isEInv && !isLeg) throw new Error('Unrecognized XML root: expected <EInvoice>, <FP>, or <Invoice>.');

  const header = getFirstBlock(xml, ['Header']);
  const data = getFirstBlock(xml, ['EInvoiceData']) || xml;
  const sup = getFirstBlock(xml, ['TaxSupervisionInfo']);
  const basic = getFirstBlock(data, ['BasicInformation']) || data;
  const buyer = getFirstBlock(data, ['BuyerInformation']) || data;
  const seller = getFirstBlock(data, ['SellerInformation']) || data;
  const label = getFirstBlock(header, ['InherentLabel']) || header;

  const invoiceCode = getFirstText(sup, ['InvoiceCode', 'Fpdm', 'FP_DM']) || getFirstText(xml, ['InvoiceCode', 'Fpdm', 'FP_DM']);
  const invoiceNumber = getFirstText(sup, ['InvoiceNumber', 'Fphm', 'FP_HM', 'InvoiceNo'])
    || getFirstText(header, ['EIid', 'InvoiceNumber'])
    || getFirstText(xml, ['InvoiceNumber', 'Fphm', 'FP_HM', 'InvoiceNo', 'EIid']);
  if (!invoiceNumber) throw new Error('Missing invoice number (<InvoiceNumber>, <EIid>, <Fphm>, or <FP_HM>).');

  const issueDate = normDate(getFirstText(sup, ['IssueTime', 'IssueDate']) || getFirstText(basic, ['RequestTime', 'IssueTime', 'Kprq', 'KP_RQ']) || getFirstText(xml, ['IssueTime', 'Kprq']));
  const invoiceType = getFirstText(getFirstBlock(label, ['GeneralOrSpecialVAT', 'EInvoiceType']), ['LabelName'])
    || getFirstText(label, ['InherentLabelName', 'LabelName'])
    || getFirstText(xml, ['InvoiceType', 'Fplx', 'EInvoiceTag'])
    || (isEInv ? '数电发票' : '传统电子发票');

  const sellerName = getFirstText(seller, ['SellerName', 'XsfMc', 'XSF_MC', 'Xfmc']);
  const sellerTaxId = normTax(getFirstText(seller, ['SellerIdNum', 'SellerTaxId', 'XsfNsrsbh', 'XSF_NSRSBH', 'Xfsh']));
  const buyerName = getFirstText(buyer, ['BuyerName', 'GmfMc', 'GMF_MC', 'Gfmc']);
  const buyerTaxId = normTax(getFirstText(buyer, ['BuyerIdNum', 'BuyerTaxId', 'GmfNsrsbh', 'GMF_NSRSBH', 'Gfsh']));

  let netC = parseYuanToCents(getFirstText(basic, ['TotalAmWithoutTax', 'AmountWithoutTax', 'Hjje', 'HJJE']));
  let taxC = parseYuanToCents(getFirstText(basic, ['TotalTaxAm', 'TaxAmount', 'Hjse', 'HJSE']));
  let totC = parseYuanToCents(getFirstText(basic, ['TotalTax-includedAmount', 'TotalTaxIncludedAmount', 'TotalTaxincludedAmount', 'Jshj', 'JSHJ', 'TotalAmount']));

  const dedupKey = makeKey(invoiceCode, invoiceNumber);
  let itemBlocks = [];
  for (const tag of ['IssuItemInformation', 'IssuItemInfo', 'COMMON_FPKJ_XMXX', 'Fpmx', 'Sph', 'Item', 'Detail']) {
    itemBlocks = getAllBlocks(data, tag);
    if (itemBlocks.length) break;
  }
  const items = itemBlocks.map((b, idx) => {
    const ac = parseYuanToCents(getFirstText(b, ['Amount', 'Je', 'XMJE', 'LineAmount']));
    const tc = parseYuanToCents(getFirstText(b, ['ComTaxAm', 'TaxAmount', 'Se', 'SE']));
    let lc = parseYuanToCents(getFirstText(b, ['TotaltaxIncludedAmount', 'TotalTax-includedAmount', 'TotalTaxIncludedAmount', 'Jshj']));
    if (lc === null && ac !== null && tc !== null) lc = ac + tc;
    return {
      invoiceKey: dedupKey, lineNo: idx + 1,
      itemName: getFirstText(b, ['ItemName', 'Xmmc', 'XMMC', 'Spmc', 'Name']),
      spec: getFirstText(b, ['SpecMod', 'Ggxh', 'GGXH', 'Spec']),
      unit: getFirstText(b, ['MeaUnits', 'Dw', 'DW', 'Unit']),
      quantity: getFirstText(b, ['Quantity', 'Xmsl', 'Spsl', 'Sl', 'Qty']),
      unitPrice: getFirstText(b, ['UnPrice', 'Xmdj', 'Dj', 'UnitPrice']),
      amountCents: ac, taxRate: fmtRate(getFirstText(b, ['TaxRate', 'Slv', 'SLV'])), taxCents: tc, totalCents: lc
    };
  });

  if (netC === null && items.length && items.every((i) => i.amountCents !== null)) netC = items.reduce((s, i) => s + i.amountCents, 0n);
  if (taxC === null && items.length && items.every((i) => i.taxCents !== null)) taxC = items.reduce((s, i) => s + i.taxCents, 0n);
  if (totC === null && netC !== null) totC = netC + (taxC ?? 0n);
  if (totC === null && netC === null) throw new Error('Missing monetary total tags (<TotalTax-includedAmount>, <TotalAmWithoutTax>, <Jshj>, or <Hjje>).');

  const warnings = [];
  if (netC !== null && taxC !== null && totC !== null && netC + taxC !== totC) {
    warnings.push(`AMOUNT_MISMATCH(${formatCents(netC)}+${formatCents(taxC)}!=${formatCents(totC)})`);
  }
  if (isEInv && !/^\d{20}$/.test(invoiceNumber)) warnings.push(`NON_20_DIGIT_EINVOICE_NO(${invoiceNumber.length}chars)`);

  return {
    schema: isEInv ? 'EInvoice' : 'Legacy',
    filePath: path.resolve(filePath), fileName: path.basename(filePath),
    dedupKey, invoiceCode, invoiceNumber, invoiceType, issueDate,
    sellerName, sellerTaxId, buyerName, buyerTaxId,
    amountWithoutTaxCents: netC ?? 0n, taxAmountCents: taxC ?? 0n, totalWithTaxCents: totC ?? 0n,
    isRedInvoice: (totC !== null && totC < 0n) || (netC !== null && netC < 0n),
    drawer: getFirstText(basic, ['Drawer', 'Kpr', 'KPR']),
    remark: getFirstText(data, ['Remark', 'Bz', 'BZ']),
    itemCount: items.length, itemSummary: items.map((i) => i.itemName).filter(Boolean).join(' / '), items, warnings
  };
}

function collectXmlFiles(inputs) {
  const files = [], seen = new Set();
  const walk = (target) => {
    const p = path.resolve(target);
    if (!fs.existsSync(p)) throw new Error(`Input path not found: ${target}`);
    const st = fs.statSync(p);
    if (st.isFile()) { if (p.toLowerCase().endsWith('.xml') && !seen.has(p)) { seen.add(p); files.push(p); } }
    else if (st.isDirectory()) { for (const e of fs.readdirSync(p, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) walk(path.join(p, e.name)); }
  };
  for (const x of inputs) walk(x);
  return files;
}

function parseCsvRows(csvText) {
  const text = csvText.startsWith(UTF8_BOM) ? csvText.slice(1) : csvText;
  const rows = [];
  let row = [], field = '', inQ = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQ) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else inQ = false; }
      else field += ch;
    } else if (ch === '"' && field === '') inQ = true;
    else if (ch === ',') { row.push(field); field = ''; }
    else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field); field = '';
      if (row.some((c) => c !== '')) rows.push(row);
      row = [];
    } else field += ch;
  }
  if (field !== '' || row.length) { row.push(field); if (row.some((c) => c !== '')) rows.push(row); }
  return rows;
}

const unwrapId = (c) => {
  let s = String(c || '').trim();
  const m = /^="([^"]*)"$/.exec(s);
  if (m) s = m[1];
  if (s.startsWith("'")) s = s.slice(1);
  return s.replace(/\s+/g, '').trim();
};

function loadHistoryKeys(historyPath) {
  const p = path.resolve(historyPath);
  if (!fs.existsSync(p)) throw new Error(`History CSV not found: ${historyPath}`);
  const rows = parseCsvRows(decodeBufferAuto(fs.readFileSync(p)));
  const keys = new Set();
  if (!rows.length) return { keys, warning: 'History CSV is empty.' };
  const hdr = rows[0].map((h) => h.trim().toLowerCase().replace(/[\s_-]+/g, ''));
  const keyIdx = hdr.findIndex((h) => ['唯一核验键', 'uniquekey'].includes(h));
  const numIdx = hdr.findIndex((h) => ['发票号码', '发票号', 'invoicenumber', 'invoiceno', 'fphm', 'eiid', '号码'].includes(h));
  const codeIdx = hdr.findIndex((h) => ['发票代码', 'invoicecode', 'fpdm'].includes(h));
  if (numIdx >= 0 || keyIdx >= 0) {
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (keyIdx >= 0 && r[keyIdx]) { const uk = unwrapId(r[keyIdx]); if (/^\d{10,12}-\d{8,20}$|^\d{8,20}$/.test(uk)) keys.add(uk); }
      if (numIdx >= 0 && r[numIdx]) {
        const num = unwrapId(r[numIdx]), code = codeIdx >= 0 ? unwrapId(r[codeIdx]) : '';
        keys.add(/^\d{10,12}-\d{8,20}$/.test(num) ? num : makeKey(code, num));
        if (/^\d{20}$/.test(num)) keys.add(num);
      }
    }
    return { keys, warning: '' };
  }
  for (const r of rows) for (const cell of r) { const v = unwrapId(cell); if (/^\d{20}$|^\d{10,12}-\d{8,20}$/.test(v)) keys.add(v); }
  return { keys, warning: 'History CSV header unmatched; scanned cells for 20-digit IDs and code-number pairs.' };
}

const escTxt = (v) => { let s = String(v ?? ''); if (s && FORMULA_RE.test(s)) s = `'${s}`; return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; };
const escNum = (v) => { const s = String(v ?? ''); return !s ? '' : (NUM_RE.test(s) ? s : escTxt(s)); };
const escId = (v) => { const s = String(v ?? '').trim(); return !s ? '' : (EXCEL_ID_RE.test(s) && /\d{8,}/.test(s) ? `"=""${s}"""` : escTxt(s)); };

function buildLedgerCsv(records) {
  const hdr = ['状态', '重复来源', '发票格式', '发票类型', '发票代码', '发票号码', '开票日期', '红字票', '购买方名称', '购买方税号', '销售方名称', '销售方税号', '不含税金额', '税额', '价税合计', '明细行数', '主要项目', '开票人', '备注', '异常提示', '源文件名'];
  const lines = [hdr.map(escTxt).join(',')];
  for (const r of records) {
    const err = r.status === 'PARSE_ERROR';
    lines.push([
      escTxt(r.status), escTxt(r.duplicateOf || ''), escTxt(r.schema || ''), escTxt(r.invoiceType || ''),
      escId(r.invoiceCode || ''), escId(r.invoiceNumber || ''), escTxt(r.issueDate || ''), escTxt(r.isRedInvoice ? '是' : '否'),
      escTxt(r.buyerName || ''), escId(r.buyerTaxId || ''), escTxt(r.sellerName || ''), escId(r.sellerTaxId || ''),
      escNum(err ? '' : formatCents(r.amountWithoutTaxCents)), escNum(err ? '' : formatCents(r.taxAmountCents)), escNum(err ? '' : formatCents(r.totalWithTaxCents)),
      escNum(r.itemCount ?? ''), escTxt(r.itemSummary || ''), escTxt(r.drawer || ''), escTxt(r.remark || ''),
      escTxt((r.issues || []).join('; ')), escTxt(r.fileName || '')
    ].join(','));
  }
  return UTF8_BOM + lines.join('\r\n') + '\r\n';
}

function buildItemsCsv(records) {
  const hdr = ['状态', '发票代码', '发票号码', '开票日期', '销售方名称', '行号', '项目名称', '规格型号', '单位', '数量', '单价', '金额(不含税)', '税率', '税额', '价税合计', '源文件名'];
  const lines = [hdr.map(escTxt).join(',')];
  for (const r of records) for (const it of (r.items || [])) {
    lines.push([
      escTxt(r.status), escId(r.invoiceCode || ''), escId(r.invoiceNumber || ''), escTxt(r.issueDate || ''), escTxt(r.sellerName || ''),
      escNum(it.lineNo), escTxt(it.itemName || ''), escTxt(it.spec || ''), escTxt(it.unit || ''), escNum(it.quantity || ''), escNum(it.unitPrice || ''),
      escNum(it.amountCents !== null ? formatCents(it.amountCents) : ''), escTxt(it.taxRate || ''),
      escNum(it.taxCents !== null ? formatCents(it.taxCents) : ''), escNum(it.totalCents !== null ? formatCents(it.totalCents) : ''), escTxt(r.fileName || '')
    ].join(','));
  }
  return UTF8_BOM + lines.join('\r\n') + '\r\n';
}

function reconcileInvoices(filePaths, opts = {}) {
  const bName = normName(opts.buyerName || ''), bTax = normTax(opts.buyerTaxId || '');
  const hist = opts.historyKeys instanceof Set ? opts.historyKeys : new Set();
  const seen = new Map(), records = [];
  let validCount = 0, duplicateBatchCount = 0, duplicateHistoryCount = 0, buyerMismatchCount = 0, parseErrorCount = 0;
  let gN = 0n, gT = 0n, gA = 0n, dN = 0n, dT = 0n, dA = 0n, rN = 0n, rT = 0n, rA = 0n;

  for (const fp of filePaths) {
    let p;
    try { p = parseInvoiceXml(decodeBufferAuto(fs.readFileSync(fp)), fp); }
    catch (err) { parseErrorCount++; records.push({ status: 'PARSE_ERROR', duplicateOf: '', filePath: path.resolve(fp), fileName: path.basename(fp), issues: [err.message], items: [] }); continue; }

    gN += p.amountWithoutTaxCents; gT += p.taxAmountCents; gA += p.totalWithTaxCents;
    const issues = [...p.warnings];
    let status = 'OK', duplicateOf = '';
    if (hist.has(p.dedupKey) || (p.invoiceNumber && hist.has(p.invoiceNumber))) {
      status = 'DUPLICATE_HISTORY'; duplicateOf = opts.historyPath ? path.basename(opts.historyPath) : 'history.csv'; duplicateHistoryCount++; issues.push('DUPLICATE_IN_HISTORY');
    } else if (seen.has(p.dedupKey)) {
      status = 'DUPLICATE_BATCH'; duplicateOf = seen.get(p.dedupKey); duplicateBatchCount++; issues.push(`DUPLICATE_OF(${duplicateOf})`);
    } else seen.set(p.dedupKey, p.fileName);

    const nBad = bName && normName(p.buyerName) !== bName, tBad = bTax && normTax(p.buyerTaxId) !== bTax;
    if (nBad) issues.push(`BUYER_NAME_MISMATCH(${p.buyerName || 'EMPTY'})`);
    if (tBad) issues.push(`BUYER_TAX_ID_MISMATCH(${p.buyerTaxId || 'EMPTY'})`);
    if ((nBad || tBad) && status === 'OK') { status = 'BUYER_MISMATCH'; buyerMismatchCount++; }
    if (status === 'OK') validCount++;
    if (status !== 'DUPLICATE_BATCH' && status !== 'DUPLICATE_HISTORY') {
      dN += p.amountWithoutTaxCents; dT += p.taxAmountCents; dA += p.totalWithTaxCents;
      if (!nBad && !tBad) { rN += p.amountWithoutTaxCents; rT += p.taxAmountCents; rA += p.totalWithTaxCents; }
    }
    records.push({ ...p, status, duplicateOf, issues });
  }
  return {
    records,
    summary: {
      totalFiles: filePaths.length, parsedCount: filePaths.length - parseErrorCount,
      validCount, duplicateBatchCount, duplicateHistoryCount, buyerMismatchCount, parseErrorCount,
      gross: { exclTax: formatCents(gN), tax: formatCents(gT), total: formatCents(gA) },
      deduped: { exclTax: formatCents(dN), tax: formatCents(dT), total: formatCents(dA) },
      reimbursable: { exclTax: formatCents(rN), tax: formatCents(rT), total: formatCents(rA) }
    }
  };
}

function runSelfTest() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'einv-selftest-'));
  try {
    const sub = path.join(dir, 'nested'); fs.mkdirSync(sub);
    const bn = '示例科技有限公司', bt = '91110108MA0012345X';
    const mk = (id, s, g, gt, n, t, a, d, it, rm = '') => `<?xml version="1.0" encoding="UTF-8"?><EInvoice><Header><EIid>${id}</EIid><InherentLabel><InherentLabelName>电子发票（普通发票）</InherentLabelName></InherentLabel></Header><EInvoiceData><SellerInformation><SellerIdNum>91310000MA1K00001X</SellerIdNum><SellerName>${s}</SellerName></SellerInformation><BuyerInformation><BuyerIdNum>${gt}</BuyerIdNum><BuyerName>${g}</BuyerName></BuyerInformation><BasicInformation><TotalAmWithoutTax>${n}</TotalAmWithoutTax><TotalTaxAm>${t}</TotalTaxAm><TotalTax-includedAmount>${a}</TotalTax-includedAmount><RequestTime>${d} 14:20:00</RequestTime><Remark>${rm}</Remark></BasicInformation><IssuItemInformation><ItemName>${it}</ItemName><Quantity>1</Quantity><UnPrice>${n}</UnPrice><Amount>${n}</Amount><TaxRate>0.06</TaxRate><ComTaxAm>${t}</ComTaxAm></IssuItemInformation></EInvoiceData><TaxSupervisionInfo><InvoiceNumber>${id}</InvoiceNumber><IssueTime>${d}</IssueTime></TaxSupervisionInfo></EInvoice>`;
    fs.writeFileSync(path.join(dir, '01-didi.xml'), mk('26312000000123456789', '滴滴出行科技有限公司', bn, bt, '100.10', '6.01', '106.11', '2026-12-01', '*运输服务*客运服务费', '=SUM(1+1) 防注入'));
    fs.writeFileSync(path.join(sub, '02-copy.xml'), mk('26312000000123456789', '滴滴出行科技有限公司', bn, bt, '100.10', '6.01', '106.11', '2026-12-01', '*运输服务*客运服务费'));
    fs.writeFileSync(path.join(dir, '03-bad-buyer.xml'), mk('26312000000999888777', '某酒店管理有限公司', '个人', '000000000000000000', '200.20', '12.01', '212.21', '2026-12-05', '*住宿服务*房费'));
    fs.writeFileSync(path.join(sub, '04-legacy.xml'), `<?xml version="1.0" encoding="UTF-8"?><FP><Fpdm>031002200111</Fpdm><Fphm>12345678</Fphm><Kprq>20261210</Kprq><GmfMc>${bn}</GmfMc><GmfNsrsbh>${bt}</GmfNsrsbh><XsfMc>上海云服务有限公司</XsfMc><Hjje>50.00</Hjje><Hjse>3.00</Hjse><Jshj>53.00</Jshj><Fpmx><Xmmc>*信息技术服务*存储费</Xmmc><Je>50.00</Je><Slv>0.06</Slv><Se>3.00</Se></Fpmx></FP>`);
    fs.writeFileSync(path.join(dir, '05-hist.xml'), mk('26312000000555666777', '北京餐饮有限公司', bn, bt, '80.00', '4.80', '84.80', '2026-11-28', '*餐饮服务*餐费'));
    const hp = path.join(dir, 'hist.csv');
    fs.writeFileSync(hp, `${UTF8_BOM}发票代码,发票号码\r\n,"=""26312000000555666777"""\r\n`);
    const res = reconcileInvoices(collectXmlFiles([dir]), { buyerName: bn, buyerTaxId: bt, historyKeys: loadHistoryKeys(hp).keys, historyPath: hp });
    assert.equal(res.summary.validCount, 2);
    assert.equal(res.summary.duplicateBatchCount, 1);
    assert.equal(res.summary.duplicateHistoryCount, 1);
    assert.equal(res.summary.buyerMismatchCount, 1);
    assert.equal(res.summary.deduped.total, '371.32');
    assert.equal(res.summary.reimbursable.total, '159.11');
    const csv = buildLedgerCsv(res.records);
    assert.ok(csv.startsWith(UTF8_BOM) && csv.includes('"=""26312000000123456789"""') && csv.includes("'=SUM(1+1)"));
    console.log(`[PASS] self-test passed: files=5, ok=2, dupBatch=1, dupHistory=1, buyerMismatch=1, deduped=${res.summary.deduped.total}, reimbursable=${res.summary.reimbursable.total}, csvBomAndGuards=OK`);
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
}

function main() {
  const argv = process.argv.slice(2);
  const opts = { targets: [], out: '', items: '', buyerName: '', buyerTaxId: '', history: '', json: false, selfTest: false, help: false };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i], next = () => { if (!argv[i + 1] || argv[i + 1].startsWith('--')) throw new Error(`Option ${a} requires a value.`); return argv[++i]; };
    if (a === '--help' || a === '-h') opts.help = true;
    else if (a === '--self-test') opts.selfTest = true;
    else if (a === '--json') opts.json = true;
    else if (a === '--out') opts.out = next();
    else if (a === '--items') opts.items = next();
    else if (a === '--buyer-name') opts.buyerName = next();
    else if (a === '--buyer-tax-id') opts.buyerTaxId = next();
    else if (a === '--history') opts.history = next();
    else if (a.startsWith('--')) throw new Error(`Unknown option: ${a}`);
    else opts.targets.push(a);
  }
  if (opts.help) { console.log('Usage: node einvoice-ledger-cli.mjs <file-or-dir...> [--out ledger.csv] [--items items.csv] [--buyer-name NAME] [--buyer-tax-id ID] [--history hist.csv] [--json] | --self-test\nSandbox: https://xiaofuqi.me/invoice/'); return; }
  if (opts.selfTest) { runSelfTest(); return; }
  if (!opts.targets.length) { console.error('Usage: node einvoice-ledger-cli.mjs <file-or-dir...> [options] | --self-test'); process.exit(1); }
  const hist = opts.history ? loadHistoryKeys(opts.history) : { keys: new Set(), warning: '' };
  if (hist.warning) console.error(`[WARN] ${hist.warning}`);
  const files = collectXmlFiles(opts.targets);
  if (!files.length) throw new Error('No .xml files found.');
  const res = reconcileInvoices(files, { buyerName: opts.buyerName, buyerTaxId: opts.buyerTaxId, historyKeys: hist.keys, historyPath: opts.history });
  const exportedFiles = [];
  if (opts.out) { const p = path.resolve(opts.out); fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, buildLedgerCsv(res.records), 'utf8'); exportedFiles.push(p); }
  if (opts.items) { const p = path.resolve(opts.items); fs.mkdirSync(path.dirname(p), { recursive: true }); fs.writeFileSync(p, buildItemsCsv(res.records), 'utf8'); exportedFiles.push(p); }
  if (opts.json) {
    console.log(JSON.stringify({
      summary: res.summary,
      records: res.records.map((r) => ({
        status: r.status, duplicateOf: r.duplicateOf || null, schema: r.schema || null, invoiceType: r.invoiceType || null,
        invoiceCode: r.invoiceCode || '', invoiceNumber: r.invoiceNumber || '', issueDate: r.issueDate || '',
        isRedInvoice: Boolean(r.isRedInvoice), buyerName: r.buyerName || '', buyerTaxId: r.buyerTaxId || '',
        sellerName: r.sellerName || '', sellerTaxId: r.sellerTaxId || '',
        amountWithoutTax: r.status === 'PARSE_ERROR' ? null : formatCents(r.amountWithoutTaxCents),
        taxAmount: r.status === 'PARSE_ERROR' ? null : formatCents(r.taxAmountCents),
        totalWithTax: r.status === 'PARSE_ERROR' ? null : formatCents(r.totalWithTaxCents),
        itemCount: r.itemCount || 0, itemSummary: r.itemSummary || '', issues: r.issues || [], fileName: r.fileName
      })),
      exportedFiles
    }, null, 2));
  } else {
    console.log(`Scanned ${res.summary.totalFiles} XML file(s): OK=${res.summary.validCount}, DUPLICATE_BATCH=${res.summary.duplicateBatchCount}, DUPLICATE_HISTORY=${res.summary.duplicateHistoryCount}, BUYER_MISMATCH=${res.summary.buyerMismatchCount}, PARSE_ERROR=${res.summary.parseErrorCount}`);
    for (const r of res.records) console.log(`  [${r.status}] ${r.dedupKey || 'N/A'} | ${r.issueDate || '-'} | ${r.status === 'PARSE_ERROR' ? 'ERR' : formatCents(r.totalWithTaxCents)} | ${r.sellerName || '-'} | ${r.fileName}${r.issues?.length ? ' | ' + r.issues.join('; ') : ''}`);
    console.log(`\nGross total        : ${res.summary.gross.total}\nDeduped total      : ${res.summary.deduped.total}\nReimbursable total : ${res.summary.reimbursable.total}\nSandbox            : https://xiaofuqi.me/invoice/`);
  }
}

try { main(); } catch (err) { console.error(`[ERROR] ${err?.message || String(err)}`); process.exit(1); }
