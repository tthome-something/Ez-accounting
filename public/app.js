// 10-K to Excel: pulls annual numbers from SEC EDGAR (XBRL company facts)
// and lays them out as an income statement, balance sheet, cash flow
// statement and a ratios sheet, then exports an .xlsx with SheetJS.

const STATEMENTS = [
  {
    sheet: "Income Statement",
    kind: "duration",
    rows: [
      { key: "rev", label: "Revenue", tags: ["Revenues", "RevenueFromContractWithCustomerExcludingAssessedTax", "RevenueFromContractWithCustomerIncludingAssessedTax", "SalesRevenueNet", "SalesRevenueGoodsNet"] },
      { key: "cogs", label: "Cost of revenue", tags: ["CostOfRevenue", "CostOfGoodsAndServicesSold", "CostOfGoodsSold", "CostOfServices"] },
      { key: "gp", label: "Gross profit", tags: ["GrossProfit"], derive: (v) => (v.rev != null && v.cogs != null ? v.rev - v.cogs : null) },
      { key: "rd", label: "Research and development", tags: ["ResearchAndDevelopmentExpense"] },
      { key: "sga", label: "Selling, general and administrative", tags: ["SellingGeneralAndAdministrativeExpense"] },
      { key: "opex", label: "Total operating expenses", tags: ["OperatingExpenses", "CostsAndExpenses"] },
      { key: "opinc", label: "Operating income", tags: ["OperatingIncomeLoss"] },
      { key: "int", label: "Interest expense", tags: ["InterestExpense", "InterestExpenseNonoperating", "InterestExpenseDebt"] },
      { key: "pretax", label: "Income before taxes", tags: ["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest", "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments"] },
      { key: "tax", label: "Income tax expense", tags: ["IncomeTaxExpenseBenefit"] },
      { key: "ni", label: "Net income", tags: ["NetIncomeLoss", "ProfitLoss"] },
      { key: "epsb", label: "EPS, basic ($ per share)", tags: ["EarningsPerShareBasic"], unit: "USD/shares" },
      { key: "epsd", label: "EPS, diluted ($ per share)", tags: ["EarningsPerShareDiluted"], unit: "USD/shares" },
    ],
  },
  {
    sheet: "Balance Sheet",
    kind: "instant",
    rows: [
      { key: "cash", label: "Cash and cash equivalents", tags: ["CashAndCashEquivalentsAtCarryingValue", "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents", "Cash"] },
      { key: "ar", label: "Accounts receivable, net", tags: ["AccountsReceivableNetCurrent", "ReceivablesNetCurrent"] },
      { key: "inv", label: "Inventory", tags: ["InventoryNet"] },
      { key: "ca", label: "Total current assets", tags: ["AssetsCurrent"] },
      { key: "ppe", label: "Property, plant and equipment, net", tags: ["PropertyPlantAndEquipmentNet"] },
      { key: "gw", label: "Goodwill", tags: ["Goodwill"] },
      { key: "ta", label: "Total assets", tags: ["Assets"] },
      { key: "ap", label: "Accounts payable", tags: ["AccountsPayableCurrent"] },
      { key: "cl", label: "Total current liabilities", tags: ["LiabilitiesCurrent"] },
      { key: "ltd", label: "Long-term debt", tags: ["LongTermDebtNoncurrent", "LongTermDebt"] },
      { key: "tl", label: "Total liabilities", tags: ["Liabilities"], derive: (v) => (v.tle != null && v.eq != null ? v.tle - v.eq : null) },
      { key: "eq", label: "Total stockholders' equity", tags: ["StockholdersEquity", "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest"] },
      { key: "tle", label: "Total liabilities and equity", tags: ["LiabilitiesAndStockholdersEquity"] },
    ],
  },
  {
    sheet: "Cash Flow",
    kind: "duration",
    rows: [
      { key: "ni", label: "Net income", tags: ["NetIncomeLoss", "ProfitLoss"] },
      { key: "da", label: "Depreciation and amortization", tags: ["DepreciationDepletionAndAmortization", "DepreciationAmortizationAndAccretionNet", "DepreciationAndAmortization", "Depreciation"] },
      { key: "sbc", label: "Stock-based compensation", tags: ["ShareBasedCompensation"] },
      { key: "ocf", label: "Net cash from operating activities", tags: ["NetCashProvidedByUsedInOperatingActivities", "NetCashProvidedByUsedInOperatingActivitiesContinuingOperations"] },
      { key: "capex", label: "Capital expenditures", tags: ["PaymentsToAcquirePropertyPlantAndEquipment", "PaymentsToAcquireProductiveAssets"] },
      { key: "icf", label: "Net cash from investing activities", tags: ["NetCashProvidedByUsedInInvestingActivities", "NetCashProvidedByUsedInInvestingActivitiesContinuingOperations"] },
      { key: "div", label: "Dividends paid", tags: ["PaymentsOfDividends", "PaymentsOfDividendsCommonStock"] },
      { key: "buy", label: "Stock buybacks", tags: ["PaymentsForRepurchaseOfCommonStock"] },
      { key: "fcf", label: "Net cash from financing activities", tags: ["NetCashProvidedByUsedInFinancingActivities", "NetCashProvidedByUsedInFinancingActivitiesContinuingOperations"] },
      { key: "free", label: "Free cash flow (operating cash minus capex)", tags: [], derive: (v) => (v.ocf != null && v.capex != null ? v.ocf - v.capex : null) },
    ],
  },
];

// Ratios: [label, numerator sheet, numerator key, denominator sheet, denominator key, number format]
const RATIOS = [
  ["Gross margin", "Income Statement", "gp", "Income Statement", "rev", "0.0%"],
  ["Operating margin", "Income Statement", "opinc", "Income Statement", "rev", "0.0%"],
  ["Net margin", "Income Statement", "ni", "Income Statement", "rev", "0.0%"],
  ["Current ratio", "Balance Sheet", "ca", "Balance Sheet", "cl", "0.00"],
  ["Debt to equity (total liabilities / equity)", "Balance Sheet", "tl", "Balance Sheet", "eq", "0.00"],
  ["Return on equity", "Income Statement", "ni", "Balance Sheet", "eq", "0.0%"],
  ["Return on assets", "Income Statement", "ni", "Balance Sheet", "ta", "0.0%"],
];

const FIRST_DATA_ROW = 5; // Excel row where line items start (rows 1-4 are headers)

function days(a, b) {
  return (new Date(b) - new Date(a)) / 86400000;
}

// Facts from 10-K filings only, full-year periods for flows, point-in-time for balances.
function annualFacts(gaap, tag, unit, kind) {
  const list = (gaap[tag] && gaap[tag].units && gaap[tag].units[unit]) || [];
  return list.filter((f) => {
    if (!/^10-K/.test(f.form || "")) return false;
    if (kind === "instant") return !f.start;
    if (!f.start) return false;
    const d = days(f.start, f.end);
    return d >= 340 && d <= 390;
  });
}

// Latest N fiscal year-end dates, based on net income (or revenue/assets as backup).
function pickPeriods(gaap, n) {
  const tries = [
    ["NetIncomeLoss", "duration"],
    ["ProfitLoss", "duration"],
    ["Revenues", "duration"],
    ["RevenueFromContractWithCustomerExcludingAssessedTax", "duration"],
    ["Assets", "instant"],
  ];
  for (const [tag, kind] of tries) {
    const ends = new Set(annualFacts(gaap, tag, "USD", kind).map((f) => f.end));
    if (ends.size) return [...ends].sort().reverse().slice(0, n).reverse(); // oldest to newest
  }
  return [];
}

// First tag with a value for that year end wins; if a year was restated, use the newest filing.
function valueAt(gaap, tags, unit, kind, end) {
  for (const tag of tags) {
    const m = annualFacts(gaap, tag, unit, kind).filter((f) => f.end === end);
    if (m.length) {
      m.sort((a, b) => (b.filed || "").localeCompare(a.filed || ""));
      return { v: m[0].val, tag };
    }
  }
  return null;
}

function buildModel(facts, ticker, years) {
  const gaap = (facts.facts && facts.facts["us-gaap"]) || {};
  const periods = pickPeriods(gaap, years);
  if (!periods.length) {
    throw new Error("No 10-K data found. Foreign companies often file a 20-F instead of a 10-K, and those aren't covered.");
  }

  const statements = STATEMENTS.map((st) => {
    const perYear = periods.map(() => ({})); // key -> raw value, for derived rows
    const rows = st.rows.map((r) => {
      const unit = r.unit || "USD";
      const values = [];
      const usedTags = new Set();
      periods.forEach((end, i) => {
        const hit = valueAt(gaap, r.tags, unit, st.kind, end);
        if (hit) {
          usedTags.add(hit.tag);
          values.push(hit.v);
          perYear[i][r.key] = hit.v;
        } else {
          values.push(null);
        }
      });
      return { ...r, unit, values, usedTags };
    });
    // Fill derived rows (like gross profit = revenue - cost) where the company didn't tag them.
    rows.forEach((r) => {
      if (!r.derive) return;
      r.values = r.values.map((val, i) => {
        if (val != null) return val;
        const d = r.derive(perYear[i]);
        if (d != null) {
          r.usedTags.add("calculated");
          perYear[i][r.key] = d;
        }
        return d;
      });
    });
    rows.forEach((r, idx) => {
      r.excelRow = FIRST_DATA_ROW + idx;
      r.source = r.usedTags.size ? [...r.usedTags].join(", ") : "not reported";
      delete r.usedTags;
    });
    return { sheet: st.sheet, rows };
  });

  const find = (sheet, key) => statements.find((s) => s.sheet === sheet).rows.find((r) => r.key === key);
  const ratios = RATIOS.map(([label, ns, nk, ds, dk, fmt]) => {
    const num = find(ns, nk);
    const den = find(ds, dk);
    const values = periods.map((_, i) => {
      const a = num.values[i];
      const b = den.values[i];
      return a != null && b ? a / b : null;
    });
    return { label, fmt, values, num: { sheet: ns, row: num.excelRow }, den: { sheet: ds, row: den.excelRow } };
  });

  return {
    company: facts.entityName || ticker,
    ticker,
    cik: String(facts.cik || "").padStart(10, "0"),
    periods,
    statements,
    ratios,
  };
}

// ---------- Excel export ----------

function colLetter(i) {
  let s = "";
  i += 1;
  while (i > 0) {
    const m = (i - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    i = Math.floor((i - 1) / 26);
  }
  return s;
}

const MONEY = '#,##0.0;(#,##0.0);"-"';
const PER_SHARE = '0.00;(0.00);"-"';

function headerCells(ws, model, title, lastCol) {
  ws.A1 = { t: "s", v: `${model.company} (${model.ticker}) - ${title}` };
  ws.A2 = { t: "s", v: "Source: SEC EDGAR, 10-K filings (XBRL). USD millions except per-share amounts." };
  ws.A4 = { t: "s", v: "Line item" };
  model.periods.forEach((end, i) => {
    ws[`${colLetter(i + 1)}4`] = { t: "s", v: `FY ending ${end}` };
  });
  if (lastCol) ws[`${colLetter(model.periods.length + 1)}4`] = { t: "s", v: lastCol };
}

function buildWorkbook(XLSX, model) {
  const wb = XLSX.utils.book_new();
  const n = model.periods.length;

  model.statements.forEach((st) => {
    const ws = {};
    headerCells(ws, model, st.sheet, "Source (XBRL tag)");
    st.rows.forEach((r) => {
      ws[`A${r.excelRow}`] = { t: "s", v: r.label };
      r.values.forEach((val, i) => {
        if (val == null) return;
        const perShare = r.unit === "USD/shares";
        ws[`${colLetter(i + 1)}${r.excelRow}`] = { t: "n", v: perShare ? val : val / 1e6, z: perShare ? PER_SHARE : MONEY };
      });
      ws[`${colLetter(n + 1)}${r.excelRow}`] = { t: "s", v: r.source };
    });
    const lastRow = FIRST_DATA_ROW + st.rows.length - 1;
    ws["!ref"] = `A1:${colLetter(n + 1)}${lastRow}`;
    ws["!cols"] = [{ wch: 44 }, ...model.periods.map(() => ({ wch: 20 })), { wch: 50 }];
    XLSX.utils.book_append_sheet(wb, ws, st.sheet);
  });

  // Ratios use live formulas that point at the statement sheets.
  const ws = {};
  headerCells(ws, model, "Ratios", null);
  ws.A2 = { t: "s", v: "Formulas reference the other sheets, so editing a number there updates these." };
  model.ratios.forEach((r, idx) => {
    const row = FIRST_DATA_ROW + idx;
    ws[`A${row}`] = { t: "s", v: r.label };
    r.values.forEach((val, i) => {
      const c = colLetter(i + 1);
      const f = `IFERROR('${r.num.sheet}'!${c}${r.num.row}/'${r.den.sheet}'!${c}${r.den.row},"")`;
      ws[`${c}${row}`] = val == null ? { t: "s", v: "", f } : { t: "n", v: val, f, z: r.fmt };
    });
  });
  ws["!ref"] = `A1:${colLetter(n)}${FIRST_DATA_ROW + model.ratios.length - 1}`;
  ws["!cols"] = [{ wch: 44 }, ...model.periods.map(() => ({ wch: 20 }))];
  XLSX.utils.book_append_sheet(wb, ws, "Ratios");

  return wb;
}

// ---------- Page ----------

function fmtMoney(v) {
  if (v == null) return "–";
  const m = v / 1e6;
  const s = Math.abs(m).toLocaleString("en-US", { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  return m < 0 ? `(${s})` : s;
}

function fmtRatio(v, fmt) {
  if (v == null) return "–";
  return fmt.includes("%") ? `${(v * 100).toFixed(1)}%` : v.toFixed(2);
}

if (typeof document !== "undefined") {
  const $ = (id) => document.getElementById(id);
  let model = null;
  let activeTab = 0;

  async function api(params) {
    const res = await fetch(`/api/sec?${new URLSearchParams(params)}`);
    if (!res.ok) {
      let msg = `Request failed (${res.status})`;
      try { msg = (await res.json()).error || msg; } catch (e) {}
      throw new Error(msg);
    }
    return res.json();
  }

  async function lookup(input) {
    const q = input.trim();
    if (/^\d{1,10}$/.test(q)) return { cik: q, ticker: q };
    const res = await api({ type: "search", q });
    const hits = ((res.hits && res.hits.hits) || []).map((h) => ({
      cik: String(h._id),
      name: (h._source && h._source.entity) || "",
      tickers: ((h._source && h._source.tickers) || "").split(/[ ,]+/).filter(Boolean),
    }));
    const up = q.toUpperCase();
    const hit =
      hits.find((h) => h.tickers.includes(up)) ||
      hits.find((h) => h.tickers.length) ||
      hits[0];
    if (!hit) throw new Error(`Couldn't find "${q}". Try the ticker (like AAPL) or the CIK number.`);
    const ticker = hit.tickers.includes(up) ? up : hit.tickers[0] || q.toUpperCase();
    return { cik: hit.cik, ticker };
  }

  function setStatus(msg, isError) {
    const el = $("status");
    el.textContent = msg;
    el.className = isError ? "status error" : "status";
  }

  function tabs() {
    return [...model.statements.map((s) => s.sheet), "Ratios"];
  }

  function renderPreview() {
    const names = tabs();
    $("tabs").innerHTML = names
      .map((n, i) => `<button type="button" class="tab${i === activeTab ? " on" : ""}" data-i="${i}">${n}</button>`)
      .join("");
    const head = `<tr><th>Line item</th>${model.periods.map((p) => `<th>FY ${p}</th>`).join("")}</tr>`;
    let body;
    if (activeTab < model.statements.length) {
      body = model.statements[activeTab].rows
        .map((r) => {
          const cells = r.values
            .map((v) => `<td>${r.unit === "USD/shares" ? (v == null ? "–" : v.toFixed(2)) : fmtMoney(v)}</td>`)
            .join("");
          return `<tr><td>${r.label}</td>${cells}</tr>`;
        })
        .join("");
    } else {
      body = model.ratios
        .map((r) => `<tr><td>${r.label}</td>${r.values.map((v) => `<td>${fmtRatio(v, r.fmt)}</td>`).join("")}</tr>`)
        .join("");
    }
    $("table").innerHTML = `<thead>${head}</thead><tbody>${body}</tbody>`;
    $("company").textContent = `${model.company} (${model.ticker})`;
    $("units").textContent = activeTab < model.statements.length ? "USD millions, except per-share" : "Calculated from the statements";
    $("preview").hidden = false;
  }

  $("tabs").addEventListener("click", (e) => {
    const b = e.target.closest(".tab");
    if (!b) return;
    activeTab = Number(b.dataset.i);
    renderPreview();
  });

  $("form").addEventListener("submit", async (e) => {
    e.preventDefault();
    const btn = $("go");
    btn.disabled = true;
    $("preview").hidden = true;
    try {
      setStatus("Looking up the company...");
      const { cik, ticker } = await lookup($("ticker").value);
      setStatus("Pulling 10-K data from SEC EDGAR...");
      const facts = await api({ type: "facts", cik });
      model = buildModel(facts, ticker, Number($("years").value));
      activeTab = 0;
      renderPreview();
      setStatus(`Found ${model.periods.length} fiscal years. Check the preview, then download.`);
    } catch (err) {
      setStatus(err.message, true);
    } finally {
      btn.disabled = false;
    }
  });

  $("download").addEventListener("click", () => {
    if (!model) return;
    const wb = buildWorkbook(window.XLSX, model);
    window.XLSX.writeFile(wb, `${model.ticker}_10-K_financials.xlsx`);
  });
}

if (typeof module !== "undefined") {
  module.exports = { buildModel, buildWorkbook, pickPeriods, annualFacts };
}
