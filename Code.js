const SS_ID = '1WLmO2i_IC-ZFriB9porYnNKnrtMZub_qCiFyQTkWSi4';
const HDR_ROW = 7, DATA_ROW = 8, LAST_ROW = 1000;
const DT_FMT = 'dd/MM/yyyy HH:mm:ss', D_FMT = 'dd/MM/yyyy', DUR_FMT = '[h]:mm:ss', NUM_FMT = 'General';   // plain numbers (no time format); values are rounded in formulas

// ---------------- formula helpers used inside the config ----------------
// r(key)        -> range of a column in the same tab, e.g.  'PO'!F8:F
// x(tab, key)   -> range of a column in another tab
const INV = 'INVENTORY_CURRENT_STOCK', LEDGER = 'STOCK_LEDGER', VENDOR = 'Vendor', LISTS = 'Lists';
const INV_RNG = `'${INV}'!$A$2:$K`;          // SKU..reorder_point
// INVENTORY columns: 1 SKU, 2 Product_Name, 6 UOM_Sales, 7 current_stock, 9 lead_time, 11 reorder_point
const invCol = (r, key, n) => `ARRAYFORMULA(IF(${r(key)}="","",IFERROR(VLOOKUP(${r(key)},${INV_RNG},${n},FALSE),"")))`;
// numeric lookup rounded to 2 decimals (stock, reorder level)
const invNum = (r, key, n) => `ARRAYFORMULA(IF(${r(key)}="","",IFERROR(ROUND(VLOOKUP(${r(key)},${INV_RNG},${n},FALSE),2),"")))`;
// last entry in STOCK_LEDGER for a SKU (ledger is appended in date order): n = column letter to return
const ledgerLast = (r, key, L) => `ARRAYFORMULA(IF(${r(key)}="","",IFERROR(XLOOKUP(${r(key)},'${LEDGER}'!$A$2:$A,'${LEDGER}'!$${L}$2:$${L},"",0,-1),"")))`;

const F = {
  // first value of `ret` in another tab where k1=a and k2=b
  lookup2: (x, tab, ret, k1, k2, a, b) =>
    `IFERROR(INDEX(FILTER(${x(tab, ret)},${x(tab, k1)}=${a},${x(tab, k2)}=${b}),1),"")`,
};

// ---------------- TAB CONFIG ----------------
const TABS = [
  // ======================= INDENT =======================
  {
    name: 'Indent',
    blocks: [
      {
        type: 'input', title: 'Step-0', what: 'Indent Raise (IMS)', who: 'IMS (Automatic)',
        how: 'IMS raises indent when stock goes below reorder level. One row per item.',
        cols: [
          { key: 'TS', label: 'Timestamp', fmt: DT_FMT },
          { key: 'INDENT_NO', label: 'Indent No' },
          { key: 'ITEM_CODE', label: 'Item Code - IMS', list: 'ITEMS' },
          { key: 'ITEM_DESC', label: 'Item Description', auto: true },
          { key: 'QTY', label: 'Indent Qty' },
          { key: 'UOM', label: 'UOM', auto: true },
          { key: 'REQ_BY', label: 'Require by Date', fmt: D_FMT, date: true },
          { key: 'REQUESTER', label: 'Requester Name' },
          { key: 'ENTRY_BY', label: 'Entered By' },
          { key: 'SPARE_2', label: 'Spare 2', spare: true },
          { key: 'SPARE_3', label: 'Spare 3', spare: true },
        ]
      },
      {
        type: 'step', no: 1, what: 'Indent Approval', who: 'Vivek', how: 'Vivek approves the indent',
        tatHrs: 4, trigger: 'TS', status: ['Approved', 'Rejected', 'Hold'],
        extras: [{ key: 'APPR_QTY', label: 'Approved Qty' }]
      },
      // Step-2 (shown as 2): select up to 3 vendors → one PDF per vendor → WhatsApp to each (web app). Done when every vendor is sent.
      {
        type: 'step', no: 13, what: 'Vendor Selection & RFQ Sent', who: 'Purchase', how: 'Select 3 vendors in the web app – PDF of items + WhatsApp to each vendor. Done when all are sent.',
        tatHrs: 2, trigger: 'S1_ACTUAL', gate: { key: 'S1_STATUS', values: ['Approved'] }, status: ['Done'],
        extras: [{ key: 'INQ_NO', label: 'Inquiry No', auto: true }, { key: 'RFQ_VENDORS', label: 'Vendors (selected)', auto: true },
        { key: 'RFQ_PDFS', label: 'PDF Links', auto: true }, { key: 'RFQ_WA', label: 'WhatsApp Sent (vendor-wise)', auto: true }]
      },
      {
        type: 'step', no: 3, what: 'Quotes Compared', who: 'Purchase', how: 'Best rate (L1 from Quotation tab) vs last Tally rate',
        tatHrs: 24, trigger: 'S13_ACTUAL', gate: { key: 'S13_STATUS', values: ['Done'] }, status: ['Done'],
        extras: [
          { key: 'N_QUOTES', label: 'No. of Quotes', auto: true },
          { key: 'L1_RATE', label: 'L1 Rate', auto: true },
          { key: 'L1_VENDOR', label: 'L1 Vendor', auto: true },
          { key: 'LAST_RATE', label: 'Last Rate (Stock Ledger)', auto: true },
          { key: 'LAST_VENDOR', label: 'Last Vendor (Stock Ledger)', auto: true },
          { key: 'SEL_VENDOR', label: 'Selected Vendor', list: 'VENDORS' },
          { key: 'SEL_RATE', label: 'Selected Rate' },
        ]
      },
      {
        type: 'step', no: 4, what: 'Vendor & Rate Approval', who: 'Vivek', how: 'Vivek approves the vendor and final (negotiated) rate per item, or sends it back for re-quote',
        tatHrs: 4, trigger: 'S3_ACTUAL', status: ['Approved', 'Rejected', 'Hold'],
        extras: [
          { key: 'APR_VENDOR', label: 'Approved Vendor', list: 'VENDORS' },
          { key: 'NEG_RATE', label: 'Negotiated Rate' },
          { key: 'APR_RATE', label: 'Final Approved Rate' },
          { key: 'APR_REMARK', label: 'Approval Remarks' },
          { key: 'PO_QTY_RAISED', label: 'PO Qty Raised', fmt: NUM_FMT, auto: true },
          { key: 'BAL_PO', label: 'Balance Qty for PO', fmt: NUM_FMT, auto: true },
        ]
      },
    ],
  },

  // ======================= QUOTATION =======================
  {
    name: 'Quotation',
    blocks: [
      {
        type: 'input', title: 'Quotation Entry', what: 'Supplier Rates', who: 'Purchase',
        how: 'One row per supplier per item. L1 is marked automatically and shown in Indent tab.',
        cols: [
          { key: 'TS', label: 'Timestamp', fmt: DT_FMT },
          { key: 'INQ_NO', label: 'Inquiry No' },
          { key: 'INDENT_NO', label: 'Indent No' },
          { key: 'ITEM_CODE', label: 'Item Code - IMS', list: 'ITEMS' },
          { key: 'ITEM_DESC', label: 'Item Description', auto: true },
          { key: 'SUPPLIER', label: 'Supplier Name', list: 'VENDORS' },
          { key: 'CONTACT', label: 'Supplier Contact' },
          { key: 'QUOT_NO', label: 'Quotation No' },
          { key: 'RATE', label: 'Basic Rate' },
          { key: 'SUP_LAST', label: 'Last Price from this Supplier (Vendor tab)', auto: true },
          { key: 'TRANSPORT', label: 'Transport (\u20b9)' },
          { key: 'LU_CHG', label: 'L/U Charges (\u20b9) - Total for Order' },
          { key: 'LANDED', label: 'Landed Total (\u20b9)' },
          { key: 'PAY_TERMS', label: 'Credit (Days)' },
          { key: 'DEL_DAYS', label: 'Delivery (Days)' },
          { key: 'VALID_UNTIL', label: 'Valid Until', fmt: D_FMT, date: true },
          { key: 'REMARKS', label: 'Remarks' },
          { key: 'IS_L1', label: 'L1?', auto: true },
          { key: 'ENTRY_BY', label: 'Entered By' },
          { key: 'SPARE_1', label: 'Spare 1', spare: true },
        ]
      },
    ],
  },

  // ======================= PO =======================
  {
    name: 'PO',
    blocks: [
      {
        type: 'input', title: 'PO Entry', what: 'PO Lines', who: 'Purchase',
        how: 'One row per item of a PO. One PO can have many rows / many indents.',
        cols: [
          { key: 'TS', label: 'Timestamp', fmt: DT_FMT },
          { key: 'PO_NO', label: 'PO No' },
          { key: 'PO_DATE', label: 'PO Date', fmt: D_FMT, date: true },
          { key: 'INDENT_NO', label: 'Indent No' },
          { key: 'ITEM_CODE', label: 'Item Code - IMS', list: 'ITEMS' },
          { key: 'ITEM_DESC', label: 'Item Description', auto: true },
          { key: 'VENDOR', label: 'Vendor', list: 'VENDORS' },
          { key: 'PO_QTY', label: 'PO Qty' },
          { key: 'UOM', label: 'UOM', auto: true },
          { key: 'RATE', label: 'Rate' },
          { key: 'AMOUNT', label: 'Amount', auto: true },
          { key: 'DELIVERY', label: 'Delivery Date (as per PO)', fmt: D_FMT, date: true },
          { key: 'VEND_APPR_AT', label: 'Vendor Approved At (Indent Step-4)', fmt: DT_FMT, auto: true },
          { key: 'PO_TYPE', label: 'PO Type' },
          { key: 'ENTRY_BY', label: 'Entered By' },
          { key: 'SPARE_3', label: 'Spare 3', spare: true },
          { key: 'SPARE_4', label: 'Spare 4', spare: true },
        ]
      },
      {
        type: 'step', no: 5, what: 'PO Made & Sent', who: 'Purchase', how: 'PO created from approved vendor & rate, PDF sent on WhatsApp and Gmail (TAT from vendor approval)',
        tatHrs: 4, trigger: 'VEND_APPR_AT', status: ['Done'],
        extras: [{ key: 'SENT_VIA', label: 'Sent Via', auto: true },
        { key: 'PO_PDF', label: 'PO PDF Link', auto: true },
        { key: 'PO_WA', label: 'WhatsApp Sent', auto: true },
        { key: 'PO_MAIL', label: 'Gmail Sent', auto: true }]
      },
      {
        type: 'step', no: 6, what: 'Vendor Accepts PO', who: 'Vendor (Auto reminders)', how: 'Automatic reminders till vendor accepts',
        tatHrs: 24, trigger: 'S5_ACTUAL', status: ['Accepted', 'Rejected']
      },
      {
        type: 'step', no: 7, what: 'Dispatch Follow-up', who: 'Purchase', how: 'Keep following up till the material is received (closes automatically when the PO line is fully received)',
        tatHrs: 48, trigger: 'S6_ACTUAL', gate: { key: 'S6_STATUS', values: ['Accepted'] }, dateKey: 'DELIVERY', sign: '-', status: ['Done'],
        extras: [{ key: 'EXP_DISPATCH', label: 'Expected Dispatch Date', fmt: D_FMT, date: true, auto: true },
        { key: 'NEXT_FUP', label: 'Next Follow-up', fmt: D_FMT, date: true, auto: true },
        { key: 'FUP_CNT', label: 'Follow-ups', fmt: NUM_FMT, auto: true },
        { key: 'LAST_FUP', label: 'Last Follow-up', fmt: DT_FMT, auto: true },
        { key: 'FOLLOW_RMK', label: 'Follow-up History', auto: true }]
      },
      {
        type: 'input', title: 'Receiving Summary', what: 'Auto from Receiving tab', who: 'Automatic',
        how: 'Partial receipts add up here. Pending 0 = Closed.',
        cols: [
          { key: 'RECD_QTY', label: 'Received Qty', auto: true },
          { key: 'REJ_QTY', label: 'Rejected Qty', auto: true },
          { key: 'SHORT_QTY', label: 'Shortfall Accepted Qty', auto: true },
          { key: 'PENDING', label: 'Pending Qty', auto: true },
          { key: 'LINE_STATUS', label: 'PO Line Status', auto: true },
          { key: 'SHORT_RMK', label: 'Shortfall Reason', auto: true },
        ]
      },
    ],
  },

  // ======================= RECEIVING =======================
  {
    name: 'Receiving',
    blocks: [
      {
        type: 'input', title: 'Receipt Entry', what: 'Material Receiving (partial allowed)', who: 'Store / Gate',
        how: 'One row per item per receipt. Same PO line can come in many rows.',
        cols: [
          { key: 'TS', label: 'Timestamp (Gate In)', fmt: DT_FMT },
          { key: 'REC_ID', label: 'RecID', auto: true },
          { key: 'PO_NO', label: 'PO No' },
          { key: 'ITEM_CODE', label: 'Item Code - IMS' },
          { key: 'ITEM_DESC', label: 'Item Description', auto: true },
          { key: 'VENDOR', label: 'Vendor', auto: true },
          { key: 'PO_QTY', label: 'PO Qty', auto: true },
          { key: 'INVOICE_NO', label: 'Invoice No' },
          { key: 'INVOICE_DATE', label: 'Invoice Date', fmt: D_FMT, date: true },
          { key: 'RECD_QTY', label: 'Received Qty' },
          { key: 'UOM', label: 'UOM', auto: true },
          { key: 'SPARE_1', label: 'Spare 1', spare: true },
          { key: 'SPARE_2', label: 'Spare 2', spare: true },
          { key: 'SPARE_3', label: 'Spare 3', spare: true },
          { key: 'SPARE_4', label: 'Spare 4', spare: true },
        ]
      },
      {
        type: 'step', no: 8, what: 'Material Received (GRN)', who: 'Srinivas', how: 'GRN No is given automatically when the material is received in the app',
        tatHrs: 2, trigger: 'TS', status: ['Done'],
        extras: [{ key: 'GRN_NO', label: 'GRN No' }]
      },
      {
        type: 'step', no: 9, what: 'Quantity & Quality Check', who: 'Accounts', how: 'Item wise: accept / reject qty with reason + photo. Pass, Partial or Fail is set automatically',
        tatHrs: 4, trigger: 'S8_ACTUAL', status: ['Pass', 'Partial', 'Fail'],
        extras: [{ key: 'PASS_QTY', label: 'Passed Qty', fmt: NUM_FMT, auto: true }, { key: 'REJ_QTY', label: 'Rejected Qty', fmt: NUM_FMT, auto: true },
        { key: 'REJ_REASON', label: 'Rejection Reason', auto: true }, { key: 'REJ_PHOTO', label: 'Rejection Photo / File', auto: true }]
      },
      {
        type: 'step', no: 14, what: 'Goods Return & Debit Note', who: 'Purchase / Accounts', how: 'Rejected qty goes back to the vendor with a debit note (PDF on WhatsApp / Gmail)',
        tatHrs: 24, trigger: 'S9_ACTUAL', gate: { key: 'S9_STATUS', values: ['Partial', 'Fail'] }, status: ['Done'],
        extras: [{ key: 'RET_DATE', label: 'Return Date', fmt: D_FMT, date: true, auto: true },
        { key: 'RET_VEHICLE', label: 'Transport / Vehicle / LR No', auto: true },
        { key: 'DN_NO', label: 'Debit Note No', auto: true },
        { key: 'DN_AMT', label: 'Debit Note Amount', fmt: NUM_FMT, auto: true },
        { key: 'DN_PDF', label: 'Debit Note PDF', auto: true },
        { key: 'DN_SENT', label: 'DN Sent Via', auto: true }]
      },
      {
        type: 'step', no: 10, what: 'Stock-in to IMS', who: 'Store', how: 'Push the QC-passed qty to IMS stock + stock ledger',
        tatHrs: 2, trigger: 'S9_ACTUAL', gate: { key: 'S9_STATUS', values: ['Pass', 'Partial'] }, status: ['Done'],
        extras: [{ key: 'STOCKIN_QTY', label: 'Qty Added to IMS', fmt: NUM_FMT, auto: true }]
      },
    ],
  },

  // ======================= BILL & PAYMENT =======================
  {
    name: 'Bill_Payment',
    blocks: [
      {
        type: 'input', title: 'Invoice Entry', what: 'Vendor Bill', who: 'Accounts',
        how: 'One row per vendor invoice. Step-11 starts when all receipt lines of the invoice are checked / stocked-in.',
        cols: [
          { key: 'TS', label: 'Timestamp', fmt: DT_FMT },
          { key: 'INVOICE_NO', label: 'Invoice No' },
          { key: 'VENDOR', label: 'Vendor', list: 'VENDORS' },
          { key: 'INVOICE_DATE', label: 'Invoice Date', fmt: D_FMT, date: true },
          { key: 'BILL_AMT', label: 'Bill Amount' },
          { key: 'CREDIT_DAYS', label: 'Credit Days' },
          { key: 'DUE_DT', label: 'Payment Due Date', fmt: D_FMT, auto: true },
          { key: 'REC_LINES', label: 'Receipt Lines', auto: true },
          { key: 'PEND_LINES', label: 'Lines Pending QC / Stock-in', auto: true },
          { key: 'DN_TOTAL', label: 'Debit Note Total', auto: true },
          { key: 'NET_PAY', label: 'Net Payable', auto: true },
          { key: 'READY_AT', label: 'All Lines Cleared At', fmt: DT_FMT, auto: true },
          { key: 'SPARE_1', label: 'Spare 1', spare: true },
          { key: 'SPARE_2', label: 'Spare 2', spare: true },
          { key: 'SPARE_3', label: 'Spare 3', spare: true },
        ]
      },
      {
        type: 'step', no: 11, what: 'Bill in Tally, 3-Way Match', who: 'Jr Accounts', how: 'Match PO + GRN + Bill, Jr Accounts approves',
        tatHrs: 24, trigger: 'READY_AT', status: ['Approved', 'Mismatch'],
        extras: [{ key: 'TALLY_VCH', label: 'Tally Voucher No' }]
      },
      {
        type: 'step', no: 12, what: 'Payment Release', who: 'Vivek', how: 'Vivek approves payment on due date (TAT = time AFTER due date)',
        tatHrs: 0, trigger: 'S11_ACTUAL', gate: { key: 'S11_STATUS', values: ['Approved'] }, dateKey: 'DUE_DT', sign: '+', status: ['Paid', 'Hold'],
        extras: [{ key: 'PAID_AMT', label: 'Amount Paid' }, { key: 'UTR', label: 'UTR / Ref No' }]
      },
    ],
  },
];

// ---------------- generic helpers ----------------
// Step number shown to people = position in the flow (internal key S13 = "Step 2", old S2 = "Step 3" …)
function stepDisp_(no) { let n = 0, out = no; TABS.forEach(t => t.blocks.forEach(b => { if (b.type === 'step') { n++; if (b.no === no) out = n; } })); return out; }
// rewrite the "Step-N" labels (row 2) of every tab with the shown numbers
function relabelSteps_() {
  const ss = getSS_(), sp = buildMaps_().spans;
  TABS.forEach(t => {
    const sh = ss.getSheetByName(t.name); if (!sh) return;
    sp[t.name].forEach(x => { if (x.block.type === 'step') sh.getRange(2, x.start).setValue('Step-' + stepDisp_(x.block.no)); });
  });
}
function getSS_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SS_ID); }
function colL_(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function safeUi_() { try { return SpreadsheetApp.getUi(); } catch (e) { return null; } }

/** Column numbers for every tab: { tabName: { key: col } } plus block spans. */
function buildMaps_() {
  const maps = {}, spans = {}, last = {};
  TABS.forEach(t => {
    const m = {}; const sp = []; let c = 1;
    t.blocks.forEach(b => {
      const start = c;
      if (b.type === 'input') {
        b.cols.forEach(f => { m[f.key] = c++; });
      } else {
        m[`S${b.no}_PLANNED`] = c++; m[`S${b.no}_ACTUAL`] = c++; m[`S${b.no}_DOER`] = c++; m[`S${b.no}_STATUS`] = c++;
        (b.extras || []).forEach(x => { m[x.key] = c++; });
        m[`S${b.no}_DELAY`] = c++;
      }
      sp.push({ block: b, start, end: c - 1 });
    });
    maps[t.name] = m; spans[t.name] = sp; last[t.name] = c - 1;
  });
  return { maps, spans, last };
}

// ---------------- SETUP ----------------
function setupPurchaseFMS() {
  const ss = getSS_();
  const ui = safeUi_();
  const existing = TABS.filter(t => ss.getSheetByName(t.name)).map(t => t.name);
  if (existing.length && ui) {
    const r = ui.alert('Rebuild Purchase FMS?', 'These tabs will be cleared including data: ' + existing.join(', ') + '. Continue?', ui.ButtonSet.YES_NO);
    if (r !== ui.Button.YES) return;
  }
  buildAll_();
}

/** Builds every FMS tab from TABS (clears them). Used by setup and by the layout upgrade. */
function buildAll_() {
  const ss = getSS_();
  // remove the old single-sheet version if it is there
  const old = ss.getSheetByName('Purchase FMS');
  if (old && ss.getSheets().length > 1) ss.deleteSheet(old);

  const { maps, spans, last } = buildMaps_();
  const rangeOf = (tab, key) => {
    const col = maps[tab][key];
    if (!col) throw new Error('Unknown column ' + tab + '.' + key);
    const L = colL_(col); return `'${tab}'!${L}${DATA_ROW}:${L}`;
  };

  // 0) helper list of unique vendor names (hidden, plain values)
  buildLists_();

  // 1) create / clear all tabs first, so cross-tab formulas find every sheet
  const sheets = TABS.map((t, idx) => {
    let sh = ss.getSheetByName(t.name);
    if (sh) {
      sh.setFrozenRows(0); sh.setFrozenColumns(0);
      sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clearDataValidations();
      sh.clear(); sh.clearConditionalFormatRules();
    } else {
      sh = ss.insertSheet(t.name, idx);
    }
    return sh;
  });
  // 2) build each tab
  TABS.forEach((t, idx) => buildTab_(sheets[idx], t, maps[t.name], spans[t.name], last[t.name], rangeOf));

  PropertiesService.getDocumentProperties().setProperty('FMS_MAPS', JSON.stringify(maps));
  PropertiesService.getDocumentProperties().setProperty('FMS_LAYOUT', FMS_LAYOUT);
  ss.setActiveSheet(ss.getSheetByName('Indent'));
  ss.toast('Purchase FMS built: Indent, Quotation, PO, Receiving, Bill_Payment.', 'Purchase FMS', 6);
}

/**
 * Safe repair – keeps all data. Converts old lookup formulas into plain values (only Planned and
 * Time Delay stay as formulas), re-applies number formats, recalculates every script column,
 * rebuilds the vendor list, saves column map and (re)installs the 9 AM auto-indent trigger.
 * Menu: Purchase FMS > Repair formats & formulas (keeps data)
 */
function repairPurchaseFMS() {
  const lay = PropertiesService.getDocumentProperties().getProperty('FMS_LAYOUT');
  let up = lay;                                                     // older layouts are upgraded one step after the other
  if (up === 'v2' || up === 'v3') { upgradeIndent_(up); upgradeQuotation_(); up = 'v6'; }   // Indent is built straight in the current layout
  if (up === 'v4') { upgradeQuotation_(); up = 'v5'; }                                          // Quotation vendor terms
  if (up === 'v5') { rebuildKeep_('Indent', OLD_KEYS_V5_INDENT, 'Indent_v5_old', 'v6'); up = 'v6'; }   // Step-4 approval columns
  if (up === 'v8') { rebuildKeep_('PO', OLD_KEYS_V8_PO, 'PO_v8_old', 'v9'); fupReopenStale_(); up = 'v9'; }   // Accept-shortfall columns
  if (up === 'v10') return rebuildKeep_('Receiving', OLD_KEYS_V10_RECV, 'Receiving_v10_old');   // 'Replacement Required?' column removed
  if (up === 'v9') { rebuildKeep_('Receiving', OLD_KEYS_V9_RECV, 'Receiving_v9_old'); grnAuto_(null); pagesAddAfter_('S9', 'S14'); return; }   // QC reason / photo, Goods Return step
  if (up === 'v6' || up === 'v7') return rebuildKeep_('PO', up === 'v6' ? OLD_KEYS_V6_PO : OLD_KEYS_V7_PO, 'PO_' + up + '_old');   // Step-5 PDF / WhatsApp / Gmail, Step-7 follow-up log
  if (lay !== FMS_LAYOUT) return upgradePurchaseFMS();
  const ss = getSS_();
  const { maps, spans, last } = buildMaps_();
  const rangeOf = (tab, key) => { const col = maps[tab][key]; if (!col) throw new Error('Unknown column ' + tab + '.' + key); const L = colL_(col); return `'${tab}'!${L}${DATA_ROW}:${L}`; };
  const nData = LAST_ROW - DATA_ROW + 1;
  convertFormulasToValues_();
  buildLists_();
  TABS.forEach(t => {
    const sh = ss.getSheetByName(t.name); if (!sh) return;
    const map = maps[t.name], r = key => rangeOf(t.name, key), x = (tab, key) => rangeOf(tab, key);
    spans[t.name].forEach(sp => {
      const b = sp.block, isStep = b.type === 'step';
      if (isStep) {
        const P = map[`S${b.no}_PLANNED`], A = map[`S${b.no}_ACTUAL`], D = map[`S${b.no}_DOER`], S = map[`S${b.no}_STATUS`], DL = map[`S${b.no}_DELAY`];
        sh.getRange(DATA_ROW, P, nData, 2).setNumberFormat(DT_FMT);
        sh.getRange(DATA_ROW, D, nData, 2).setNumberFormat('@').clearDataValidations();
        sh.getRange(DATA_ROW, DL, nData, 1).setNumberFormat(DUR_FMT).setFontColor('#cc0000');
      }
      (isStep ? (b.extras || []) : b.cols).forEach(f => {
        const c = map[f.key];
        sh.getRange(DATA_ROW, c, nData, 1).clearDataValidations();           // no drop-downs in the sheet
        if (f.auto) sh.getRange(DATA_ROW, c, nData, 1).setBackground('#f3f3f3');
        sh.getRange(DATA_ROW, c, nData, 1).setNumberFormat(f.fmt || (NUM_KEYS_FMT.indexOf(f.key) >= 0 ? NUM_FMT : 'General'));
      });
    });
  });
  PropertiesService.getDocumentProperties().setProperty('FMS_MAPS', JSON.stringify(maps));
  relabelSteps_();
  recalc_();
  installDailyIndentTrigger();
  SpreadsheetApp.flush();
  try { ss.toast('Done: lookup formulas replaced by script values, formats fixed, vendor list rebuilt, 9 AM trigger installed.', 'Purchase FMS', 8); } catch (e) { }
}
const NUM_KEYS_FMT = ['NEG_RATE', 'APR_RATE', 'TRANSPORT', 'LU_CHG', 'LANDED', 'QTY', 'APPR_QTY', 'L1_RATE', 'LAST_RATE', 'SEL_RATE', 'RATE', 'PO_QTY', 'AMOUNT', 'RECD_QTY', 'REJ_QTY', 'SHORT_QTY', 'PENDING',
  'PASS_QTY', 'DN_AMT', 'BILL_AMT', 'DN_TOTAL', 'NET_PAY', 'PAID_AMT', 'STOCKIN_QTY', 'SUP_LAST', 'N_QUOTES', 'CREDIT_DAYS', 'DEL_DAYS'];

function buildTab_(sh, t, map, spans, lastCol, rangeOf) {
  const r = key => rangeOf(t.name, key);
  const x = (tab, key) => rangeOf(tab, key);
  const nData = LAST_ROW - DATA_ROW + 1;

  if (sh.getMaxColumns() < lastCol) sh.insertColumnsAfter(sh.getMaxColumns(), lastCol - sh.getMaxColumns());
  if (sh.getMaxRows() < LAST_ROW) sh.insertRowsAfter(sh.getMaxRows(), LAST_ROW - sh.getMaxRows());

  sh.getRange(1, 1, LAST_ROW, lastCol).setFontFamily('Arial').setFontSize(9);
  sh.getRange('A1').setFormula('=NOW()').setNumberFormat(DT_FMT).setFontSize(8);
  sh.getRange(2, 1, 5, 1).setValues([['Steps'], ['What'], ['Who'], ['How'], ['When (TAT)']])
    .setBackground('#0c1b33').setFontColor('#ffffff').setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  const autoCols = [];   // columns filled by formulas / script (grey)
  const statusRanges = [];

  spans.forEach((sp, i) => {
    const b = sp.block;
    const start = i === 0 ? 2 : sp.start;  // column A holds the row labels
    const width = sp.end - start + 1;
    const put = (row, val, bg, fc, bold) => {
      const rg = sh.getRange(row, start, 1, width);
      if (width > 1) rg.merge();
      rg.setValue(val).setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true);
      if (bg) rg.setBackground(bg);
      if (fc) rg.setFontColor(fc);
      if (bold) rg.setFontWeight('bold');
    };
    const isStep = b.type === 'step';
    put(2, isStep ? 'Step-' + stepDisp_(b.no) : b.title, '#0c1b33', '#ffffff', true);
    put(3, b.what, isStep ? '#990000' : '#38761d', '#ffffff', true);
    put(4, b.who, '#ffffff', '#000000', true);
    put(5, b.how, '#ffffff', '#000000', false);
    if (isStep) {
      put(6, b.tatHrs / 24, '#fff2cc', '#000000', true);
      sh.getRange(6, start).setNumberFormat(DUR_FMT);
    } else {
      put(6, '', '#ffffff');
    }
    sh.getRange(2, sp.start, LAST_ROW - 1, sp.end - sp.start + 1)
      .setBorder(null, true, null, true, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

    // ---- row-7 headers
    const fields = isStep ? (b.extras || []) : b.cols;
    if (isStep) {
      const P = map[`S${b.no}_PLANNED`], A = map[`S${b.no}_ACTUAL`], D = map[`S${b.no}_DOER`],
        S = map[`S${b.no}_STATUS`], DL = map[`S${b.no}_DELAY`];
      const tat = `$${colL_(P)}$6`;
      const trig = r(b.trigger);
      const gate = b.gate ? `REGEXMATCH(${r(b.gate.key)}&"","^(${b.gate.values.join('|')})$")` : 'TRUE';
      const value = b.dateKey ? `IF(${r(b.dateKey)}="",${trig},${r(b.dateKey)}${b.sign}${tat})` : `${trig}+${tat}`;
      sh.getRange(HDR_ROW, P).setFormula(`={"Planned";ARRAYFORMULA(IF(${trig}="","",IF(${gate},${value},"")))}`);
      sh.getRange(HDR_ROW, A).setValue('Actual');
      sh.getRange(HDR_ROW, D).setValue('Doer Name');
      sh.getRange(HDR_ROW, S).setValue('Status');
      const Pr = r(`S${b.no}_PLANNED`), Ar = r(`S${b.no}_ACTUAL`);
      sh.getRange(HDR_ROW, DL).setFormula(
        `={"Time Delay";ARRAYFORMULA(IF(${Pr}="","",IF(${Ar}="",IF($A$1>${Pr},$A$1-${Pr},""),IF(${Ar}>${Pr},${Ar}-${Pr},""))))}`);

      sh.getRange(DATA_ROW, P, nData, 2).setNumberFormat(DT_FMT);
      sh.getRange(DATA_ROW, DL, nData, 1).setNumberFormat(DUR_FMT).setFontColor('#cc0000');
      autoCols.push(P, A, D, DL);
      statusRanges.push(sh.getRange(DATA_ROW, S, nData, 1));
    }
    fields.forEach(f => {
      const c = map[f.key];
      if (f.auto) {                       // filled by script (recalc_), no sheet formula
        sh.getRange(HDR_ROW, c).setValue(f.label);
        autoCols.push(c);
      } else {
        sh.getRange(HDR_ROW, c).setValue(f.label);
      }
      const rg = sh.getRange(DATA_ROW, c, nData, 1);
      rg.setNumberFormat(f.fmt || (NUM_KEYS_FMT.indexOf(f.key) >= 0 ? NUM_FMT : 'General'));
      if (f.spare) rg.setBackground('#fbfbfb');   // reserved for future fields
    });
  });

  autoCols.forEach(c => sh.getRange(DATA_ROW, c, nData, 1).setBackground('#f3f3f3'));

  sh.getRange(HDR_ROW, 1, 1, lastCol).setBackground('#45818e').setFontColor('#ffffff').setFontWeight('bold')
    .setWrap(true).setVerticalAlignment('bottom');
  sh.setRowHeight(HDR_ROW, 48);
  sh.setRowHeight(5, 48);
  sh.setColumnWidths(1, lastCol, 115);
  sh.setFrozenRows(HDR_ROW);
  sh.setFrozenColumns(1);

  if (statusRanges.length) {
    const rule = (vals, bg) => vals.map(v => SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(v).setBackground(bg).setRanges(statusRanges).build());
    sh.setConditionalFormatRules([].concat(
      rule(['Approved', 'Done', 'Accepted', 'Pass', 'Paid'], '#d9ead3'),
      rule(['Rejected', 'Fail', 'Mismatch'], '#f4cccc'),
      rule(['Hold', 'Partial'], '#fff2cc')));
  }
}

// ---------------- auto stamp Actual + Doer ----------------
function onEdit(e) { handleEdit_(e); }

function handleEdit_(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const tab = TABS.find(t => t.name === sh.getName());
  if (!tab || e.range.getLastRow() < DATA_ROW) return;
  stampStatus_(e, sh, tab);
  // keep script columns (description, L1, balance, receiving summary …) up to date
  let lock = null;
  try { lock = LockService.getScriptLock(); if (!lock.tryLock(10000)) lock = null; } catch (err) { lock = null; }
  try { recalc_(tab.name); } catch (err) { } finally { if (lock) lock.releaseLock(); }
}

function stampStatus_(e, sh, tab) {
  const row = e.range.getRow();
  if (row < DATA_ROW || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;

  const saved = PropertiesService.getDocumentProperties().getProperty('FMS_MAPS');
  const map = (saved ? JSON.parse(saved) : buildMaps_().maps)[tab.name];
  const col = e.range.getColumn();
  const step = tab.blocks.find(b => b.type === 'step' && map[`S${b.no}_STATUS`] === col);
  if (!step) return;

  const planned = sh.getRange(row, map[`S${step.no}_PLANNED`]);
  const actual = sh.getRange(row, map[`S${step.no}_ACTUAL`]);
  const doer = sh.getRange(row, map[`S${step.no}_DOER`]);
  const val = e.range.getValue();

  if (val === '' || val === null) { actual.clearContent(); doer.clearContent(); return; }
  if (planned.getValue() === '') {
    e.range.setValue(e.oldValue || '');
    e.source.toast('Step-' + stepDisp_(step.no) + ' is not planned yet. Complete the previous step first.', 'Purchase FMS', 5);
    return;
  }
  if (actual.getValue() === '') actual.setValue(new Date());
  let who = '';
  try { who = Session.getActiveUser().getEmail(); } catch (err) { }
  doer.setValue(who || step.who);
}

// ---------------- Step-0: auto indent from IMS stock ----------------
/**
 * Adds an Indent row for every SKU where current_stock < reorder_point
 * and the SKU has no OPEN indent (open = not Rejected at Step-1 and
 * Balance Qty for PO > 0, or not yet approved).
 * Indent Qty = reorder_point - current_stock (rounded up).
 * Require by Date = today + lead_time days.
 */
function autoRaiseIndents() {
  try { buildLists_(); } catch (e) { }
  const res = raiseIndentsCore_();
  try { getSS_().toast(res.count ? res.count + ' item(s) added under ' + res.indentNo : 'No new items below reorder level.', 'Purchase FMS', 6); } catch (e) { }
}

function raiseIndentsCore_() {
  if (PropertiesService.getDocumentProperties().getProperty('FMS_LAYOUT') !== FMS_LAYOUT) return { raised: 0, msg: 'Layout update pending – run Repair' };
  const ss = getSS_();
  const inv = ss.getSheetByName(INV).getDataRange().getValues();
  const sh = ss.getSheetByName('Indent');
  const map = buildMaps_().maps['Indent'];
  const last = Math.max(sh.getLastRow(), HDR_ROW);
  const rows = last >= DATA_ROW ? sh.getRange(DATA_ROW, 1, last - DATA_ROW + 1, sh.getLastColumn()).getValues() : [];

  const open = new Set();
  rows.forEach(r => {
    const code = r[map.ITEM_CODE - 1];
    if (!code) return;
    const s1 = r[map.S1_STATUS - 1], bal = r[map.BAL_PO - 1];
    const closed = s1 === 'Rejected' || (r[map.S4_STATUS - 1] === 'Rejected') || (bal !== '' && Number(bal) <= 0);
    if (!closed) open.add(String(code).trim());
  });

  const now = new Date();
  const out = [];
  inv.slice(1).forEach(r => {
    const sku = String(r[0]).trim(), stock = Number(r[6]) || 0, rop = Number(r[10]) || 0, lead = Number(r[8]) || 0;
    if (!sku || rop <= 0 || stock >= rop || open.has(sku)) return;
    out.push({ sku, qty: Math.ceil(rop - stock), req: new Date(now.getTime() + lead * 86400000) });
  });
  if (!out.length) return { count: 0, indentNo: '' };

  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const indentNo = nextIndentNo_();
    let row = lastDataRow_(sh, map) + 1;
    if (row + out.length - 1 > LAST_ROW) throw new Error('Indent sheet is full \u2013 add rows.');
    writeCols_(sh, map, row, out.map(o => ({ TS: now, INDENT_NO: indentNo, ITEM_CODE: o.sku, QTY: o.qty, REQ_BY: o.req, REQUESTER: 'IMS Auto' })),
      ['TS', 'INDENT_NO', 'ITEM_CODE', 'QTY', 'REQ_BY', 'REQUESTER']);
    SpreadsheetApp.flush();
    recalc_('Indent');
    return { count: out.length, indentNo };
  } finally { lock.releaseLock(); }
}

/** Runs autoRaiseIndents every day at ~9 AM. */
function installDailyIndentTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoRaiseIndents').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoRaiseIndents').timeBased().everyDays(1).atHour(9).create();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Purchase FMS')
    .addItem('Raise indents for items below reorder level', 'autoRaiseIndents')
    .addSeparator()
    .addItem('Repair formats & formulas (keeps data)', 'repairPurchaseFMS')
    .addItem('Build / Rebuild FMS tabs (clears data)', 'setupPurchaseFMS')
    .addToUi();
}

// =====================================================================
//  SCRIPT CALCULATIONS (no heavy sheet formulas)
//  Only Planned + Time Delay stay as formulas. Every other derived
//  column (description, UOM, L1, PO qty raised, balance, receiving
//  summary, bill totals …) is written as plain values by recalc_().
//  recalc_ runs after every web-app save and on sheet edits.
// =====================================================================
const RECALC_DEPS = {           // when tab X changes → these tabs must be recalculated
  Indent: ['Indent', 'PO'], Quotation: ['Quotation', 'Indent'], PO: ['PO', 'Indent', 'Receiving'],
  Receiving: ['Receiving', 'PO', 'Bill_Payment'], Bill_Payment: ['Bill_Payment'],
};
const NEEDS = {                 // tabs whose data each target reads
  Indent: ['Indent', 'Quotation', 'PO'], Quotation: ['Quotation'], PO: ['PO', 'Indent', 'Receiving'],
  Receiving: ['Receiving', 'PO'], Bill_Payment: ['Bill_Payment', 'Receiving'],
};

/** Recalculate script columns. changed = tab name(s) that changed; empty = everything. */
function recalc_(changed) {
  if (PropertiesService.getDocumentProperties().getProperty('FMS_LAYOUT') !== FMS_LAYOUT) return;   // columns not upgraded yet – never write into the wrong column
  const ss = getSS_(), maps = buildMaps_().maps;
  let targets = TABS.map(t => t.name);
  if (changed) { const set = {};[].concat(changed).forEach(c => (RECALC_DEPS[c] || [c]).forEach(t => set[t] = 1)); targets = Object.keys(set); }
  const need = {}; targets.forEach(t => NEEDS[t].forEach(n => need[n] = 1));
  const D = {};
  Object.keys(need).forEach(name => {
    const sh = ss.getSheetByName(name); if (!sh) return;
    const m = maps[name], last = lastDataRow_(sh, m);
    const vals = last >= DATA_ROW ? sh.getRange(DATA_ROW, 1, last - DATA_ROW + 1, sh.getLastColumn()).getValues() : [];
    D[name] = { sh, m, vals, g: (r, k) => (m[k] ? r[m[k] - 1] : '') };
  });
  const K = (...a) => a.map(x => String(x == null ? '' : x).trim().toUpperCase()).join('|');
  const num = v => (v === '' || v == null || isNaN(Number(v))) ? 0 : Number(v);
  const r2 = v => Math.round(v * 100) / 100;

  // lazy master data (only read when a snapshot column is empty)
  let INVM = null, LEDM = null, VENM = null;
  const inv = () => {
    if (INVM) return INVM; INVM = {};
    const s = ss.getSheetByName(INV), n = s.getLastRow();
    if (n > 1) s.getRange(2, 1, n - 1, 11).getValues().forEach(r => { if (r[0] !== '') INVM[K(r[0])] = r; });
    return INVM;
  };
  const led = () => {
    if (LEDM) return LEDM; LEDM = {};
    const s = ss.getSheetByName(LEDGER), n = s ? s.getLastRow() : 0;
    if (n > 1) s.getRange(2, 1, n - 1, 6).getValues().forEach(r => {
      const k = K(r[0]); if (!k || r[5] === '') return; const t = r[3] instanceof Date ? r[3].getTime() : 0;
      if (!LEDM[k] || t >= LEDM[k].t) LEDM[k] = { t, rate: r[5], vendor: r[2] };
    });
    return LEDM;
  };
  const ven = () => {                       // Vendor tab: VENDOR_NAME | SKU(desc) | DATE | PRICE … → last price per supplier|item
    if (VENM) return VENM; VENM = {};
    const s = ss.getSheetByName(VENDOR), n = s ? s.getLastRow() : 0;
    if (n > 1) s.getRange(2, 1, n - 1, 4).getValues().forEach(r => { if (r[0] !== '' && r[3] !== '') VENM[K(r[0], r[1])] = r[3]; });
    return VENM;
  };

  // ---------- aggregates from source tabs (rebuilt before each target, so values written for one tab feed the next) ----------
  let A = {};
  const buildAgg = () => {
    A = {};
    if (D.Quotation) {
      const q = D.Quotation; A.quote = {};
      q.vals.forEach(r => {
        const k = K(q.g(r, 'INDENT_NO'), q.g(r, 'ITEM_CODE')), rate = q.g(r, 'RATE'); if (!q.g(r, 'INDENT_NO')) return;
        const o = A.quote[k] || (A.quote[k] = { n: 0, min: null, ven: '' }); o.n++;
        if (rate !== '' && !isNaN(Number(rate)) && (o.min === null || Number(rate) < o.min)) { o.min = Number(rate); o.ven = q.g(r, 'SUPPLIER'); }
      });
    }
    if (D.PO) {
      const p = D.PO; A.poRaised = {}; A.poLine = {};
      p.vals.forEach(r => {
        if (!p.g(r, 'PO_NO')) return;
        const k = K(p.g(r, 'INDENT_NO'), p.g(r, 'ITEM_CODE')); A.poRaised[k] = (A.poRaised[k] || 0) + num(p.g(r, 'PO_QTY'));
        const pk = K(p.g(r, 'PO_NO'), p.g(r, 'ITEM_CODE'));
        if (!A.poLine[pk]) A.poLine[pk] = { desc: p.g(r, 'ITEM_DESC'), vendor: p.g(r, 'VENDOR'), qty: p.g(r, 'PO_QTY'), uom: p.g(r, 'UOM') };
      });
    }
    if (D.Indent) {
      const d = D.Indent; A.s4 = {};
      d.vals.forEach(r => { if (d.g(r, 'S4_STATUS') === 'Approved') { const k = K(d.g(r, 'INDENT_NO'), d.g(r, 'ITEM_CODE')); if (!A.s4[k]) A.s4[k] = d.g(r, 'S4_ACTUAL'); } });
    }
    if (D.Receiving) {
      const v = D.Receiving; A.recv = {}; A.inv = {};
      v.vals.forEach(r => {
        if (!v.g(r, 'TS')) return;
        const pk = K(v.g(r, 'PO_NO'), v.g(r, 'ITEM_CODE'));
        const o = A.recv[pk] || (A.recv[pk] = { recd: 0, rej: 0 }); o.recd += num(v.g(r, 'RECD_QTY')); o.rej += num(v.g(r, 'REJ_QTY'));
        const ik = K(v.g(r, 'INVOICE_NO'), v.g(r, 'VENDOR')); if (!v.g(r, 'INVOICE_NO')) return;
        const b = A.inv[ik] || (A.inv[ik] = { lines: 0, pend: 0, dn: 0, last: 0 });
        b.lines++; b.dn += num(v.g(r, 'DN_AMT'));
        const s9 = v.g(r, 'S9_STATUS');                                  // line still open: QC / stock-in / goods return not finished
        if ((v.g(r, 'S10_ACTUAL') === '' && s9 !== 'Fail') || ((s9 === 'Partial' || s9 === 'Fail') && v.g(r, 'S14_ACTUAL') === '')) b.pend++;
        [v.g(r, 'S10_ACTUAL'), v.g(r, 'S9_ACTUAL'), v.g(r, 'S14_ACTUAL')].forEach(x => { if (x instanceof Date && x.getTime() > b.last) b.last = x.getTime(); });
      });
    }

  };

  // ---------- per-tab calculators: return { KEY: value } for one row ----------
  const CALC = {
    Indent: (r, g) => {
      const code = g('ITEM_CODE'), k = K(g('INDENT_NO'), code), o = {};
      if (code !== '' && (g('ITEM_DESC') === '' || g('UOM') === '')) {
        const it = inv()[K(code)];
        if (it) { if (g('ITEM_DESC') === '') o.ITEM_DESC = it[1]; if (g('UOM') === '') o.UOM = it[5]; }
      }
      if (code !== '' && g('LAST_RATE') === '') { const l = led()[K(code)]; if (l) { o.LAST_RATE = l.rate; o.LAST_VENDOR = l.vendor; } }
      const q = (A.quote || {})[k];
      o.N_QUOTES = g('INDENT_NO') === '' ? '' : (q ? q.n : 0);
      o.L1_RATE = q && q.min !== null ? q.min : ''; o.L1_VENDOR = q && q.min !== null ? q.ven : '';
      const raised = g('INDENT_NO') === '' ? '' : ((A.poRaised || {})[k] || 0);
      o.PO_QTY_RAISED = raised;
      o.BAL_PO = g('S4_STATUS') === 'Approved' ? r2(num(g('APPR_QTY') === '' ? g('QTY') : g('APPR_QTY')) - num(raised)) : '';
      return o;
    },
    Quotation: (r, g) => {
      const o = {}, code = g('ITEM_CODE');
      if (code !== '' && g('ITEM_DESC') === '') { const it = inv()[K(code)]; if (it) o.ITEM_DESC = it[1]; }
      const desc = o.ITEM_DESC || g('ITEM_DESC');
      if (g('SUP_LAST') === '' && desc !== '' && g('SUPPLIER') !== '') { const p = ven()[K(g('SUPPLIER'), desc)]; if (p !== undefined) o.SUP_LAST = p; }
      const q = (A.quote || {})[K(g('INDENT_NO'), code)];
      o.IS_L1 = g('RATE') !== '' && q && q.min !== null && Number(g('RATE')) === q.min ? 'L1' : '';
      return o;
    },
    PO: (r, g) => {
      const o = {}, code = g('ITEM_CODE'); if (g('PO_NO') === '') return o;
      if (code !== '' && (g('ITEM_DESC') === '' || g('UOM') === '')) { const it = inv()[K(code)]; if (it) { if (g('ITEM_DESC') === '') o.ITEM_DESC = it[1]; if (g('UOM') === '') o.UOM = it[5]; } }
      o.AMOUNT = g('PO_QTY') === '' ? '' : r2(num(g('PO_QTY')) * num(g('RATE')));
      const ap = (A.s4 || {})[K(g('INDENT_NO'), code)]; o.VEND_APPR_AT = ap || (String(g('INDENT_NO')).trim() === '' ? g('TS') : '');   // Direct PO: Step-5 TAT starts at PO entry
      const rc = (A.recv || {})[K(g('PO_NO'), code)] || { recd: 0, rej: 0 };
      o.RECD_QTY = r2(rc.recd); o.REJ_QTY = r2(rc.rej);
      const sq = num(g('SHORT_QTY'));                                  // qty the buyer agreed not to receive (Accept Shortfall at Step 7)
      o.PENDING = r2(num(g('PO_QTY')) - rc.recd + rc.rej - sq);
      o.LINE_STATUS = o.PENDING <= 0 && sq > 0 ? 'Short Closed' : rc.recd === 0 ? 'Open' : (o.PENDING <= 0 ? 'Closed' : 'Partial');
      return o;
    },
    Receiving: (r, g, row) => {
      const o = {}; if (g('TS') === '') return o;
      if (g('REC_ID') === '') o.REC_ID = 'REC-' + String(row - HDR_ROW).padStart(4, '0');
      const pl = (A.poLine || {})[K(g('PO_NO'), g('ITEM_CODE'))];
      if (pl) { o.ITEM_DESC = pl.desc; o.VENDOR = pl.vendor; o.PO_QTY = pl.qty; o.UOM = pl.uom; }
      return o;
    },
    Bill_Payment: (r, g) => {
      const o = {}; if (g('INVOICE_NO') === '') return o;
      const d = g('INVOICE_DATE'), cd = g('CREDIT_DAYS');
      o.DUE_DT = d instanceof Date && cd !== '' ? new Date(d.getTime() + num(cd) * 86400000) : '';
      const b = (A.inv || {})[K(g('INVOICE_NO'), g('VENDOR'))] || { lines: 0, pend: 0, dn: 0, last: 0 };
      o.REC_LINES = b.lines; o.PEND_LINES = b.pend; o.DN_TOTAL = r2(b.dn); o.NET_PAY = r2(num(g('BILL_AMT')) - b.dn);
      o.READY_AT = b.lines > 0 && b.pend === 0 && b.last ? new Date(b.last) : '';
      return o;
    },
  };

  // ---------- apply: write only the columns that changed ----------
  const same = (a, b) => (a instanceof Date ? a.getTime() : a) === (b instanceof Date ? b.getTime() : b) || (a === '' && b === null);
  const order = TABS.map(x => x.name).filter(n => targets.indexOf(n) >= 0);
  order.forEach(name => {
    const d = D[name]; if (!d || !d.vals.length) return;
    buildAgg();
    const t = TABS.find(x => x.name === name), keys = [];
    t.blocks.forEach(b => (b.type === 'input' ? b.cols : (b.extras || [])).forEach(f => { if (f.auto) keys.push(f.key); }));
    const cols = {}; keys.forEach(k => cols[k] = d.vals.map(r => [r[d.m[k] - 1]]));
    let dirty = {};
    d.vals.forEach((r, i) => {
      const o = CALC[name](r, k => d.g(r, k), DATA_ROW + i);
      Object.keys(o).forEach(k => { if (cols[k] && !same(cols[k][i][0], o[k])) { cols[k][i][0] = o[k]; r[d.m[k] - 1] = o[k]; dirty[k] = 1; } });
    });
    Object.keys(dirty).forEach(k => d.sh.getRange(DATA_ROW, d.m[k], cols[k].length, 1).setValues(cols[k]));
  });
}

/** Vendor drop-down list (hidden 'Lists' sheet) as plain values, case-insensitive unique. */
function buildLists_() {
  const ss = getSS_(), v = ss.getSheetByName(VENDOR), n = v ? v.getLastRow() : 0, seen = {}, out = [];
  if (n > 1) v.getRange(2, 1, n - 1, 1).getValues().forEach(r => { const s = String(r[0]).trim(), k = s.toUpperCase(); if (s && !seen[k]) { seen[k] = 1; out.push(s); } });
  const vm = ss.getSheetByName('Vendor_Master'), vn = vm ? vm.getLastRow() : 0;      // vendors added from the web app
  if (vn > 1) vm.getRange(2, 1, vn - 1, 1).getValues().forEach(r => { const s = String(r[0]).trim(), k = s.toUpperCase(); if (s && !seen[k]) { seen[k] = 1; out.push(s); } });
  out.sort((a, b) => a.toUpperCase() < b.toUpperCase() ? -1 : 1);
  const lists = ss.getSheetByName(LISTS) || ss.insertSheet(LISTS);
  lists.clear(); lists.getRange(1, 1).setValue('Vendors');
  if (out.length) lists.getRange(2, 1, out.length, 1).setValues(out.map(x => [x]));
  lists.hideSheet();
}

/**
 * One-time conversion of an existing sheet: replaces the old row-7 array formulas of
 * script columns by their current values (data is kept), then recalculates everything.
 */
function convertFormulasToValues_() {
  const ss = getSS_(), maps = buildMaps_().maps, nData = LAST_ROW - DATA_ROW + 1;
  TABS.forEach(t => {
    const sh = ss.getSheetByName(t.name); if (!sh) return;
    t.blocks.forEach(b => (b.type === 'input' ? b.cols : (b.extras || [])).forEach(f => {
      if (!f.auto) return;
      const c = maps[t.name][f.key], hdr = sh.getRange(HDR_ROW, c);
      if (!hdr.getFormula()) { if (hdr.getValue() !== f.label) hdr.setValue(f.label); return; }
      const vals = sh.getRange(DATA_ROW, c, nData, 1).getValues();
      hdr.setValue(f.label);
      sh.getRange(DATA_ROW, c, nData, 1).setValues(vals);
    }));
  });
  SpreadsheetApp.flush();
}


// =====================================================================
//  LAYOUT UPGRADE (v2): removes Stock/Reorder from Indent, adds spare
//  columns to every entry block, removes sheet drop-downs.
//  Keeps all data: old sheets are copied to "<tab>_old" (hidden) first.
// =====================================================================
const FMS_LAYOUT = 'v11';
// Indent column order of older layouts – used once by upgradeIndent_()
const OLD_KEYS_V2_INDENT = ["TS", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "QTY", "UOM", "REQ_BY", "REQUESTER", "ENTRY_BY", "RFQ_SENT", "SPARE_3", "S1_PLANNED", "S1_ACTUAL", "S1_DOER", "S1_STATUS", "APPR_QTY", "S1_DELAY", "S2_PLANNED", "S2_ACTUAL", "S2_DOER", "S2_STATUS", "INQ_NO", "S2_DELAY", "S3_PLANNED", "S3_ACTUAL", "S3_DOER", "S3_STATUS", "N_QUOTES", "L1_RATE", "L1_VENDOR", "LAST_RATE", "LAST_VENDOR", "SEL_VENDOR", "SEL_RATE", "S3_DELAY", "S4_PLANNED", "S4_ACTUAL", "S4_DOER", "S4_STATUS", "PO_QTY_RAISED", "BAL_PO", "S4_DELAY"];
// v3 = what an earlier Repair built: old Step-2 "Rate Request" with Inquiry No + Vendor 1-3 / PDF / WhatsApp columns
const OLD_KEYS_V3_INDENT = ["TS", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "QTY", "UOM", "REQ_BY", "REQUESTER", "ENTRY_BY", "SPARE_2", "SPARE_3", "S1_PLANNED", "S1_ACTUAL", "S1_DOER", "S1_STATUS", "APPR_QTY", "S1_DELAY", "S2_PLANNED", "S2_ACTUAL", "S2_DOER", "S2_STATUS", "INQ_NO", "RFQ_V1", "RFQ_PDF1", "RFQ_WA1", "RFQ_V2", "RFQ_PDF2", "RFQ_WA2", "RFQ_V3", "RFQ_PDF3", "RFQ_WA3", "S2_DELAY", "S3_PLANNED", "S3_ACTUAL", "S3_DOER", "S3_STATUS", "N_QUOTES", "L1_RATE", "L1_VENDOR", "LAST_RATE", "LAST_VENDOR", "SEL_VENDOR", "SEL_RATE", "S3_DELAY", "S4_PLANNED", "S4_ACTUAL", "S4_DOER", "S4_STATUS", "PO_QTY_RAISED", "BAL_PO", "S4_DELAY"];
/** Rebuild only the Indent tab in the current layout (v4: Step-2 = Vendor Selection & RFQ Sent, old "Rate Request" step removed).
 *  Data is read by the old column order and written back by key. Backup: Indent_<from>_old (hidden). */
function upgradeIndent_(from) {
  const ss = getSS_(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = ss.getSheetByName('Indent'), keys = from === 'v3' ? OLD_KEYS_V3_INDENT : OLD_KEYS_V2_INDENT;
    const col = sh.getRange(DATA_ROW, 1, LAST_ROW - DATA_ROW + 1, 1).getValues();
    let last = 0; col.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
    const rows = last ? sh.getRange(DATA_ROW, 1, last, keys.length).getValues() : [];
    const bn = 'Indent_' + from + '_old', bk = ss.getSheetByName(bn); if (bk) ss.deleteSheet(bk);
    const cp = sh.copyTo(ss).setName(bn); cp.getDataRange().copyTo(cp.getDataRange(), { contentsOnly: true }); cp.hideSheet();
    const k = x => keys.indexOf(x);
    rows.forEach(r => {
      // old "Rate Request" step done → new Vendor Selection step done (same time / person)
      if (r[k('S2_ACTUAL')] !== '') { r.S13 = [r[k('S2_ACTUAL')], r[k('S2_DOER')], 'Done']; }
      // a wrong calculation wrote numbers into these status cells – a status is never a number
      ['S3_STATUS', 'S4_STATUS'].forEach(x => { if (typeof r[k(x)] === 'number') r[k(x)] = ''; });
    });
    const { maps, spans, last: lastCol } = buildMaps_(), m = maps.Indent;
    const rangeOf = (tab, key) => { const c = maps[tab][key]; if (!c) throw new Error('Unknown column ' + tab + '.' + key); const L = colL_(c); return `'${tab}'!${L}${DATA_ROW}:${L}`; };
    sh.setFrozenRows(0); sh.setFrozenColumns(0);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clearDataValidations();
    sh.clear(); sh.clearConditionalFormatRules();
    buildTab_(sh, TABS.find(t => t.name === 'Indent'), m, spans.Indent, lastCol.Indent, rangeOf);
    const AUTO = {}; TABS.find(t => t.name === 'Indent').blocks.forEach(b => (b.type === 'input' ? b.cols : (b.extras || [])).forEach(f => { if (f.auto) AUTO[f.key] = 1; }));
    if (rows.length) keys.forEach((key, j) => {
      if (!m[key] || /_PLANNED$|_DELAY$/.test(key) || (AUTO[key] && key !== 'INQ_NO')) return;   // auto columns are recalculated
      sh.getRange(DATA_ROW, m[key], rows.length, 1).setValues(rows.map(r => [r[j]]));
    });
    if (rows.length) sh.getRange(DATA_ROW, m.S13_ACTUAL, rows.length, 3).setValues(rows.map(r => r.S13 || ['', '', '']));
    // permission: old Rate Request (S2) → Vendor Selection (S13)
    try {
      const cs = ss.getSheetByName('Credentials'); if (cs && cs.getLastRow() > 1) {
        const cv = cs.getDataRange().getValues(), ai = cv[0].map(x => String(x).trim().toUpperCase()).indexOf('ACCESS PAGES');
        if (ai >= 0) cv.slice(1).forEach((r, i) => {
          let p = String(r[ai] || '').split(/[,;\s]+/).filter(Boolean); if (p.indexOf('S2') < 0) return;
          p = p.filter(x => x !== 'S2'); if (p.indexOf('S13') < 0) p.push('S13'); cs.getRange(i + 2, ai + 1).setValue(p.join(','));
        });
      }
    } catch (e) { }
    relabelSteps_();
    const dp = PropertiesService.getDocumentProperties(); dp.setProperty('FMS_MAPS', JSON.stringify(maps)); dp.setProperty('FMS_LAYOUT', 'v4');   // Quotation tab is upgraded right after
    SpreadsheetApp.flush();
    recalc_();
    try { if (typeof rfqResyncAll_ === 'function') rfqResyncAll_(); } catch (e) { }
    try { ss.toast('Indent tab upgraded: Step-2 = Vendor Selection & RFQ Sent. Data kept, backup: ' + bn + ' (hidden).', 'Purchase FMS', 10); } catch (e) { }
  } finally { lock.releaseLock(); }
}
// Quotation column order of layouts v1-v4 – used once by upgradeQuotation_()
const OLD_KEYS_V4_QUOT = ["TS", "INQ_NO", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "SUPPLIER", "CONTACT", "RATE", "SUP_LAST", "DEL_DAYS", "PAY_TERMS", "REMARKS", "IS_L1", "SPARE_1", "SPARE_2", "SPARE_3"];
/** v4 → v5: rebuild only the Quotation tab (vendor terms columns). Data is kept by key, backup: Quotation_v4_old (hidden). */
function upgradeQuotation_() {
  const ss = getSS_(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = ss.getSheetByName('Quotation'), keys = OLD_KEYS_V4_QUOT;
    const col = sh.getRange(DATA_ROW, 1, LAST_ROW - DATA_ROW + 1, 1).getValues();
    let last = 0; col.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
    const rows = last ? sh.getRange(DATA_ROW, 1, last, keys.length).getValues() : [];
    const bn = 'Quotation_v4_old', bk = ss.getSheetByName(bn); if (bk) ss.deleteSheet(bk);
    const cp = sh.copyTo(ss).setName(bn); cp.getDataRange().copyTo(cp.getDataRange(), { contentsOnly: true }); cp.hideSheet();
    const { maps, spans, last: lastCol } = buildMaps_(), m = maps.Quotation;
    const rangeOf = (tab, key) => { const c = maps[tab][key]; if (!c) throw new Error('Unknown column ' + tab + '.' + key); const L = colL_(c); return `'${tab}'!${L}${DATA_ROW}:${L}`; };
    sh.setFrozenRows(0); sh.setFrozenColumns(0);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clearDataValidations();
    sh.clear(); sh.clearConditionalFormatRules();
    buildTab_(sh, TABS.find(t => t.name === 'Quotation'), m, spans.Quotation, lastCol.Quotation, rangeOf);
    if (rows.length) keys.forEach((key, j) => {
      if (!m[key] || /^SPARE_/.test(key) || key === 'IS_L1') return;
      sh.getRange(DATA_ROW, m[key], rows.length, 1).setValues(rows.map(r => [r[j]]));
    });
    relabelSteps_();
    const dp = PropertiesService.getDocumentProperties(); dp.setProperty('FMS_MAPS', JSON.stringify(maps)); dp.setProperty('FMS_LAYOUT', 'v5');
    SpreadsheetApp.flush();
    recalc_();
    try { ss.toast('Quotation tab upgraded: vendor terms columns added. Data kept, backup: ' + bn + ' (hidden).', 'Purchase FMS', 10); } catch (e) { }
  } finally { lock.releaseLock(); }
}

// Indent column order of layout v4/v5 (before Step-4 approval columns) – used once by rebuildKeep_()
const OLD_KEYS_V5_INDENT = ["TS", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "QTY", "UOM", "REQ_BY", "REQUESTER", "ENTRY_BY", "SPARE_2", "SPARE_3", "S1_PLANNED", "S1_ACTUAL", "S1_DOER", "S1_STATUS", "APPR_QTY", "S1_DELAY", "S13_PLANNED", "S13_ACTUAL", "S13_DOER", "S13_STATUS", "INQ_NO", "RFQ_VENDORS", "RFQ_PDFS", "RFQ_WA", "S13_DELAY", "S3_PLANNED", "S3_ACTUAL", "S3_DOER", "S3_STATUS", "N_QUOTES", "L1_RATE", "L1_VENDOR", "LAST_RATE", "LAST_VENDOR", "SEL_VENDOR", "SEL_RATE", "S3_DELAY", "S4_PLANNED", "S4_ACTUAL", "S4_DOER", "S4_STATUS", "PO_QTY_RAISED", "BAL_PO", "S4_DELAY"];
// PO column order of layouts v1-v6 (before Step-5 PDF / WhatsApp / Gmail columns)
const OLD_KEYS_V6_PO = ["TS", "PO_NO", "PO_DATE", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "UOM", "RATE", "AMOUNT", "DELIVERY", "VEND_APPR_AT", "PO_TYPE", "ENTRY_BY", "SPARE_3", "SPARE_4", "S5_PLANNED", "S5_ACTUAL", "S5_DOER", "S5_STATUS", "SENT_VIA", "S5_DELAY", "S6_PLANNED", "S6_ACTUAL", "S6_DOER", "S6_STATUS", "S6_DELAY", "S7_PLANNED", "S7_ACTUAL", "S7_DOER", "S7_STATUS", "EXP_DISPATCH", "FOLLOW_RMK", "S7_DELAY", "RECD_QTY", "REJ_QTY", "PENDING", "LINE_STATUS"];
// PO column order of layout v7 (before Step-7 follow-up log columns)
const OLD_KEYS_V7_PO = ["TS", "PO_NO", "PO_DATE", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "UOM", "RATE", "AMOUNT", "DELIVERY", "VEND_APPR_AT", "PO_TYPE", "ENTRY_BY", "SPARE_3", "SPARE_4", "S5_PLANNED", "S5_ACTUAL", "S5_DOER", "S5_STATUS", "SENT_VIA", "PO_PDF", "PO_WA", "PO_MAIL", "S5_DELAY", "S6_PLANNED", "S6_ACTUAL", "S6_DOER", "S6_STATUS", "S6_DELAY", "S7_PLANNED", "S7_ACTUAL", "S7_DOER", "S7_STATUS", "EXP_DISPATCH", "FOLLOW_RMK", "S7_DELAY", "RECD_QTY", "REJ_QTY", "PENDING", "LINE_STATUS"];
// auto columns whose data must survive a tab rebuild (written by the app, not recalculated)
const OLD_KEYS_V8_PO = ["TS", "PO_NO", "PO_DATE", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "UOM", "RATE", "AMOUNT", "DELIVERY", "VEND_APPR_AT", "PO_TYPE", "ENTRY_BY", "SPARE_3", "SPARE_4", "S5_PLANNED", "S5_ACTUAL", "S5_DOER", "S5_STATUS", "SENT_VIA", "PO_PDF", "PO_WA", "PO_MAIL", "S5_DELAY", "S6_PLANNED", "S6_ACTUAL", "S6_DOER", "S6_STATUS", "S6_DELAY", "S7_PLANNED", "S7_ACTUAL", "S7_DOER", "S7_STATUS", "EXP_DISPATCH", "NEXT_FUP", "FUP_CNT", "LAST_FUP", "FOLLOW_RMK", "S7_DELAY", "RECD_QTY", "REJ_QTY", "PENDING", "LINE_STATUS"];
const OLD_KEYS_V9_RECV = ["TS", "REC_ID", "PO_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "INVOICE_NO", "INVOICE_DATE", "RECD_QTY", "UOM", "SPARE_1", "SPARE_2", "SPARE_3", "SPARE_4", "S8_PLANNED", "S8_ACTUAL", "S8_DOER", "S8_STATUS", "GRN_NO", "S8_DELAY", "S9_PLANNED", "S9_ACTUAL", "S9_DOER", "S9_STATUS", "PASS_QTY", "REJ_QTY", "RETURNED", "DN_NO", "DN_AMT", "S9_DELAY", "S10_PLANNED", "S10_ACTUAL", "S10_DOER", "S10_STATUS", "STOCKIN_QTY", "S10_DELAY"];
const OLD_KEYS_V10_RECV = ["TS", "REC_ID", "PO_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "INVOICE_NO", "INVOICE_DATE", "RECD_QTY", "UOM", "SPARE_1", "SPARE_2", "SPARE_3", "SPARE_4", "S8_PLANNED", "S8_ACTUAL", "S8_DOER", "S8_STATUS", "GRN_NO", "S8_DELAY", "S9_PLANNED", "S9_ACTUAL", "S9_DOER", "S9_STATUS", "PASS_QTY", "REJ_QTY", "REJ_REASON", "REJ_PHOTO", "S9_DELAY", "S14_PLANNED", "S14_ACTUAL", "S14_DOER", "S14_STATUS", "RET_DATE", "RET_VEHICLE", "REPLACE", "DN_NO", "DN_AMT", "DN_PDF", "DN_SENT", "S14_DELAY", "S10_PLANNED", "S10_ACTUAL", "S10_DOER", "S10_STATUS", "STOCKIN_QTY", "S10_DELAY"];
const KEEP_AUTO = { PASS_QTY: 1, REJ_QTY: 1, REJ_REASON: 1, REJ_PHOTO: 1, RET_DATE: 1, RET_VEHICLE: 1, REPLACE: 1, DN_NO: 1, DN_AMT: 1, DN_PDF: 1, DN_SENT: 1, STOCKIN_QTY: 1, SHORT_QTY: 1, SHORT_RMK: 1, INQ_NO: 1, SENT_VIA: 1, PO_PDF: 1, PO_WA: 1, PO_MAIL: 1, EXP_DISPATCH: 1, NEXT_FUP: 1, FUP_CNT: 1, LAST_FUP: 1, FOLLOW_RMK: 1 };
function layoutDone_() {
  const dp = PropertiesService.getDocumentProperties(); dp.setProperty('FMS_MAPS', JSON.stringify(buildMaps_().maps)); dp.setProperty('FMS_LAYOUT', FMS_LAYOUT);
  SpreadsheetApp.flush(); recalc_();
}
/** Rebuild one tab in the current layout. Data is read by the old column order and written back by key
 *  (formula / auto / spare columns are rebuilt). Backup: <bn> (hidden). Ends with layout = current. */
function rebuildKeep_(name, keys, bn, toLayout) {
  const ss = getSS_(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const sh = ss.getSheetByName(name);
    const col = sh.getRange(DATA_ROW, 1, LAST_ROW - DATA_ROW + 1, 1).getValues();
    let last = 0; col.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
    const rows = last ? sh.getRange(DATA_ROW, 1, last, keys.length).getValues() : [];
    const bk = ss.getSheetByName(bn); if (bk) ss.deleteSheet(bk);
    const cp = sh.copyTo(ss).setName(bn); cp.getDataRange().copyTo(cp.getDataRange(), { contentsOnly: true }); cp.hideSheet();
    const { maps, spans, last: lastCol } = buildMaps_(), m = maps[name], tab = TABS.find(t => t.name === name);
    const rangeOf = (tb, key) => { const c = maps[tb][key]; if (!c) throw new Error('Unknown column ' + tb + '.' + key); const L = colL_(c); return `'${tb}'!${L}${DATA_ROW}:${L}`; };
    sh.setFrozenRows(0); sh.setFrozenColumns(0);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart().clearDataValidations();
    sh.clear(); sh.clearConditionalFormatRules();
    buildTab_(sh, tab, m, spans[name], lastCol[name], rangeOf);
    const AUTO = {}; tab.blocks.forEach(b => (b.type === 'input' ? b.cols : (b.extras || [])).forEach(f => { if (f.auto || f.formula) AUTO[f.key] = 1; }));
    if (rows.length) keys.forEach((key, j) => {
      if (!m[key] || /_PLANNED$|_DELAY$/.test(key) || (AUTO[key] && !KEEP_AUTO[key] && !/^RFQ_/.test(key))) return;
      sh.getRange(DATA_ROW, m[key], rows.length, 1).setValues(rows.map(r => [r[j]]));
    });
    relabelSteps_();
    const dp = PropertiesService.getDocumentProperties(); dp.setProperty('FMS_MAPS', JSON.stringify(maps)); dp.setProperty('FMS_LAYOUT', toLayout || FMS_LAYOUT);
    SpreadsheetApp.flush();
    recalc_();
    try { if (name === 'Indent' && typeof rfqResyncAll_ === 'function') rfqResyncAll_(); } catch (e) { }
    try { ss.toast(name + ' tab upgraded to the new layout. Data kept, backup: ' + bn + ' (hidden).', 'Purchase FMS', 10); } catch (e) { }
  } finally { lock.releaseLock(); }
}

const OLD_KEYS_V1 = { "Indent": ["TS", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "STOCK", "REORDER", "QTY", "UOM", "REQ_BY", "REQUESTER", "S1_PLANNED", "S1_ACTUAL", "S1_DOER", "S1_STATUS", "APPR_QTY", "S1_DELAY", "S2_PLANNED", "S2_ACTUAL", "S2_DOER", "S2_STATUS", "INQ_NO", "S2_DELAY", "S3_PLANNED", "S3_ACTUAL", "S3_DOER", "S3_STATUS", "N_QUOTES", "L1_RATE", "L1_VENDOR", "LAST_RATE", "LAST_VENDOR", "SEL_VENDOR", "SEL_RATE", "S3_DELAY", "S4_PLANNED", "S4_ACTUAL", "S4_DOER", "S4_STATUS", "PO_QTY_RAISED", "BAL_PO", "S4_DELAY"], "Quotation": ["TS", "INQ_NO", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "SUPPLIER", "CONTACT", "RATE", "SUP_LAST", "DEL_DAYS", "PAY_TERMS", "REMARKS", "IS_L1"], "PO": ["TS", "PO_NO", "PO_DATE", "INDENT_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "UOM", "RATE", "AMOUNT", "DELIVERY", "VEND_APPR_AT", "S5_PLANNED", "S5_ACTUAL", "S5_DOER", "S5_STATUS", "SENT_VIA", "S5_DELAY", "S6_PLANNED", "S6_ACTUAL", "S6_DOER", "S6_STATUS", "S6_DELAY", "S7_PLANNED", "S7_ACTUAL", "S7_DOER", "S7_STATUS", "EXP_DISPATCH", "FOLLOW_RMK", "S7_DELAY", "RECD_QTY", "REJ_QTY", "PENDING", "LINE_STATUS"], "Receiving": ["TS", "REC_ID", "PO_NO", "ITEM_CODE", "ITEM_DESC", "VENDOR", "PO_QTY", "INVOICE_NO", "INVOICE_DATE", "RECD_QTY", "UOM", "S8_PLANNED", "S8_ACTUAL", "S8_DOER", "S8_STATUS", "GRN_NO", "S8_DELAY", "S9_PLANNED", "S9_ACTUAL", "S9_DOER", "S9_STATUS", "PASS_QTY", "REJ_QTY", "RETURNED", "DN_NO", "DN_AMT", "S9_DELAY", "S10_PLANNED", "S10_ACTUAL", "S10_DOER", "S10_STATUS", "STOCKIN_QTY", "S10_DELAY"], "Bill_Payment": ["TS", "INVOICE_NO", "VENDOR", "INVOICE_DATE", "BILL_AMT", "CREDIT_DAYS", "DUE_DT", "REC_LINES", "PEND_LINES", "DN_TOTAL", "NET_PAY", "READY_AT", "S11_PLANNED", "S11_ACTUAL", "S11_DOER", "S11_STATUS", "TALLY_VCH", "S11_DELAY", "S12_PLANNED", "S12_ACTUAL", "S12_DOER", "S12_STATUS", "PAID_AMT", "UTR", "S12_DELAY"] };

function upgradePurchaseFMS() {
  const ss = getSS_(), lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    // 1) read old data by the v1 column order + backup copy
    const data = {};
    TABS.forEach(t => {
      const sh = ss.getSheetByName(t.name), keys = OLD_KEYS_V1[t.name]; if (!sh || !keys) return;
      const col = sh.getRange(DATA_ROW, 1, LAST_ROW - DATA_ROW + 1, 1).getValues();
      let last = 0; col.forEach((r, i) => { if (r[0] !== '') last = i + 1; });
      data[t.name] = last ? sh.getRange(DATA_ROW, 1, last, keys.length).getValues() : [];
      const bk = ss.getSheetByName(t.name + '_old'); if (bk) ss.deleteSheet(bk);
      const cp = sh.copyTo(ss).setName(t.name + '_old');
      cp.getDataRange().copyTo(cp.getDataRange(), { contentsOnly: true });   // backup as plain values (no formula load)
      cp.hideSheet();
    });
    // 2) rebuild all tabs in the new layout
    buildAll_();
    // 3) write data back by column key (Planned / Delay are formulas, skipped)
    const maps = buildMaps_().maps;
    TABS.forEach(t => {
      const rows = data[t.name], keys = OLD_KEYS_V1[t.name]; if (!rows || !rows.length) return;
      const sh = ss.getSheetByName(t.name), m = maps[t.name];
      keys.forEach((k, j) => {
        if (!m[k] || /_PLANNED$|_DELAY$/.test(k)) return;
        sh.getRange(DATA_ROW, m[k], rows.length, 1).setValues(rows.map(r => [r[j]]));
      });
    });
    SpreadsheetApp.flush();
    recalc_();
    installDailyIndentTrigger();
    try { ss.toast('Layout upgraded: data kept, spare columns added, drop-downs removed. Backup tabs: *_old (hidden).', 'Purchase FMS', 10); } catch (e) { }
  } finally { lock.releaseLock(); }
}