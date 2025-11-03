import React, { useMemo, useState } from "react";
import { Card, CardContent } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Upload, Calculator, FileSpreadsheet, TrendingUp, DollarSign, HelpCircle, ChevronRight, ChevronDown, X, CheckCircle2, XCircle } from "lucide-react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import {
  LineChart,
  Line,
  BarChart,
  Bar,
  PieChart,
  Pie,
  Cell,
  XAxis,
  YAxis,
  Tooltip,
  Legend,
  CartesianGrid,
  ResponsiveContainer,
  Sankey,
} from "recharts";

// -----------------------------
// Utility: currency formatter
// -----------------------------
const fmt = (n:number) => n?.toLocaleString(undefined, { style: "currency", currency: "USD" }) ?? "-";
const pct = (n:number) => (n*100).toFixed(1) + "%";

// -----------------------------
// Type definitions
// -----------------------------
interface Txn {
  date: Date;
  description: string;
  amount: number; // negative = outflow (default assumption); positive = inflow
  raw: any;
  source?: string;
}

type LogLevel = 'info' | 'warn' | 'error'
interface UploadLog { time: Date; level: LogLevel; message: string }

// -----------------------------
// Categorization heuristics
// -----------------------------
// Bootstrap maps: keep defaults intact; UI edits go to local, persisted rules
const CATEGORY_KEYWORDS_BOOTSTRAP: Record<string, string[]> = {
  Groceries: ["SAFEWAY", "TRADER JOE", "WHOLEFDS", "WHOLE FOODS", "ROUSES", "KAUFLAND", "SMART AND FINAL", "WALMART", "WM SUPERCENTER", "99 RANCH"],
  Dining: ["STARBUCKS", "MCDONALD", "PIZZA", "DINER", "CAFE", "RESTAURANT", "SUSHI", "BART-CLIPPER", "HYATT REG NEW ORLNS F&", "ZIO", "BLUE GINGKO", "COLDSTONE"],
  "Gas & Auto": ["ARCO", "CHEVRON", "SHELL", "MORAGA SERVICE", "ACURA", "FASTRAK", "WAY.COM", "PARKING"],
  Travel: ["LYFT", "UBER", "BOLT", "FRONTIER", "SOUTHWEST", "HYATT", "AIR", "BRITISH AIRWAYS", "LHR", "OAKLAND ARENA", "HOTEL"],
  Entertainment: ["FANDANGO", "CINEMARK", "MUSEUM", "SCIENCEWORKS", "FOOSBALL", "AXS", "ZOO", "AQUALAND", "TICKETS"],
  Shopping: ["BEST BUY", "TJMAXX", "ROSS", "MARSHALLS", "HOMEGOODS", "HOBBY LOBBY", "MICHAELS", "ZARA", "DOLLAR TREE", "DOLLAR GENERAL", "AMAZON", "3DAY BLINDS"],
  "Health & Wellness": ["CVS", "PHARMACY", "ORINDA AQUATICS", "SWIM", "DENTAL", "VISION"],
  Utilities: ["PG&E", "COMCAST", "XFINITY", "AT&T", "VERIZON", "VZWRLSS", "RENT-A-SPACE", "STORAGE", "WASTE", "TRANSFER STATION"],
  Subscriptions: ["MICROSOFT", "GOOGLE ONE", "ADOBE", "NETFLIX", "SPOTIFY", "HULU"],
};

const INCOME_KEYWORDS_BOOTSTRAP: Record<string, string[]> = {
  Payroll: ["PAYROLL", "PAY CHECK", "DIRECT DEP", "DIR DEP", "SALARY", "WAGES", "PAYROLL DEP", "ACH ELECTRONIC CREDIT"],
  Refunds: ["REFUND", "REVERSAL", "RETURN", "CREDIT ADJUSTMENT"],
  Interest: ["INTEREST", "INT ", "INT."],
  Dividends: ["DIVIDEND", "DIV ", "DIV."],
};

const CATEGORY_ORDER = [
  "Groceries",
  "Dining",
  "Gas & Auto",
  "Travel",
  "Entertainment",
  "Shopping",
  "Health & Wellness",
  "Utilities",
  "Subscriptions",
  // Inflow categories
  "Payroll",
  "Refunds",
  "Interest",
  "Dividends",
  "Other Income",
  "Transfers (Internal)",
  "Transfers (External)",
  "Other",
];

function normalizeToken(s: string){
  return (s || '').toUpperCase().trim();
}

function categorizeWithRules(desc: string, amount:number, spendRules: Record<string,string[]>, incomeRules: Record<string,string[]>): string {
  const up = (desc||"").toUpperCase();
  // Transfers & payments first (can be inflow or outflow)
  if (/PAYMENT|TRANSFER|PAY YOURSELF|PAYRANGE|ZELLE|VENMO|PAYMENT THANK YOU/i.test(up)) return "Transfers";
  if (amount > 0) {
    for (const [cat, keys] of Object.entries(incomeRules)) {
      if (keys.some(k => up.includes(k))) return cat;
    }
    return "Other Income";
  }
  // Map outflows by keywords
  for (const [cat, keys] of Object.entries(spendRules)) {
    if (keys.some(k => up.includes(k))) return cat;
  }
  return "Other";
}

const isTransferLike = (desc: string) => /PAYMENT|TRANSFER|PAY YOURSELF|PAYRANGE|ZELLE|VENMO|PAYMENT THANK YOU/i.test(desc || "");

// Robust CSV/XLSX sniffers
function normalizeRecords(rows:any[], source?: string): Txn[] {
  // Try common column names and return the ACTUAL key from the object
  const guess = (obj:any, aliases:string[]) => {
    const lowerActual = Object.keys(obj).map(k => ({ k, lk: k.toLowerCase() }));
    for (const alias of aliases) {
      const la = alias.toLowerCase();
      const hit = lowerActual.find(entry => entry.lk.includes(la));
      if (hit) return hit.k; // return real object key, not the alias
    }
    return undefined;
  };
  const toNumber = (v:any): number | null => {
    if (v === undefined || v === null) return null;
    const s = String(v).trim();
    if (!s) return null;
    // Handle parentheses negatives: (123.45)
    const isParenNeg = /^\(.+\)$/.test(s);
    const cleaned = s.replace(/[,\s]/g, '').replace(/[^0-9.\-]/g, '');
    const n = parseFloat(cleaned);
    if (isNaN(n)) return null;
    return isParenNeg ? -Math.abs(n) : n;
  };

  const txns: Txn[] = [];
  for (const r of rows) {
    if (!r) continue;
    const dateKey = guess(r, ["date", "transaction date", "posted", "post date"]);
    const descKey = guess(r, ["description", "merchant", "name", "details"]);
    const amountKey = guess(r, ["amount", "amt", "value"]);
    const debitKey = guess(r, ["debit"]);
    const creditKey = guess(r, ["credit"]);
    if (!dateKey || !descKey || (!amountKey && !debitKey && !creditKey)) continue;

    let amount: number | null = null;
    if (debitKey || creditKey) {
      const debit = toNumber(r[debitKey as string]) ?? 0;
      const credit = toNumber(r[creditKey as string]) ?? 0;
      amount = credit - debit; // positive inflow (credit), negative outflow (debit)
    } else if (amountKey) {
      amount = toNumber(r[amountKey]);
    }
    if (amount === null || isNaN(amount)) continue;

    // Parse date: try native, then MM/DD/YYYY, then MM-DD-YYYY
    const rawDate = r[dateKey];
    let d = new Date(rawDate);
    if (isNaN(d.getTime())) {
      const s = String(rawDate);
      const m1 = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
      const m2 = s.match(/^(\d{1,2})-(\d{1,2})-(\d{2,4})$/);
      if (m1) d = new Date(Number(m1[3].length===2? '20'+m1[3]: m1[3]), Number(m1[1]) - 1, Number(m1[2]));
      else if (m2) d = new Date(Number(m2[3].length===2? '20'+m2[3]: m2[3]), Number(m2[1]) - 1, Number(m2[2]));
    }
    if (isNaN(d.getTime())) continue;

    txns.push({
      date: d,
      description: String(r[descKey] ?? "").trim(),
      amount,
      raw: r,
      source,
    });
  }
  return txns
    .filter(t => !isNaN(t.date.getTime()))
    .sort((a,b) => a.date.getTime() - b.date.getTime());
}

function monthKey(d:Date){
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}`;
}

// Mortgage math
function mortgagePayment(loan:number, apr:number, termYears:number){
  const n = termYears*12;
  const r = apr/12;
  return loan * r * Math.pow(1+r, n) / (Math.pow(1+r, n)-1);
}

function ltv(currentBalance:number, homeValue:number){
  return currentBalance / homeValue;
}

// -----------------------------
// Main App
// -----------------------------
type PendingSignCheck = {
  fileName: string;
  normal: Txn[];
  flipped: Txn[];
};

export default function LoanModel({ section = 'accounts' }: { section?: 'accounts'|'reports'|'loans'|'settings' }){
  const [rows, setRows] = useState<Txn[]>([]);
  const [flipSign, setFlipSign] = useState(false); // if your CSV uses positive=outflow
  const [logs, setLogs] = useState<UploadLog[]>([]);
  const [showHelp, setShowHelp] = useState(false);
  const [logsOpen, setLogsOpen] = useState(false);
  const [sankeyStartMonth, setSankeyStartMonth] = useState<string>("");
  const [sankeyEndMonth, setSankeyEndMonth] = useState<string>("");
  const [excludeInternalTransfers, setExcludeInternalTransfers] = useState<boolean>(false);
  const [overrides, setOverrides] = useState<Record<string, string>>({}); // key => category
  const [reclassQuery, setReclassQuery] = useState<string>("");
  const [reclassLimit, setReclassLimit] = useState<number>(30);
  const [accountFilterOpen, setAccountFilterOpen] = useState<boolean>(false);
  const [selectedAccounts, setSelectedAccounts] = useState<string[]>([]); // empty = all
  const [drill, setDrill] = useState<{title:string, rows:Array<{label:string, amount:number}>}|null>(null);
  const [cashFlowTab, setCashFlowTab] = useState<'three'|'combo'>('three');
  const [appTab, setAppTab] = useState<'analyze'|'settings'>('analyze');
  const [pendingSignChecks, setPendingSignChecks] = useState<PendingSignCheck[]>([]);

  // Persist/load preferences
  React.useEffect(() => {
    try {
      const saved = localStorage.getItem('txnOverridesV1');
      if (saved) setOverrides(JSON.parse(saved));
    } catch {}
    try {
      const savedPref = localStorage.getItem('excludeInternalTransfersV1');
      if (savedPref) setExcludeInternalTransfers(savedPref === 'true');
    } catch {}
  }, []);
  React.useEffect(() => {
    try { localStorage.setItem('txnOverridesV1', JSON.stringify(overrides)); } catch {}
  }, [overrides]);
  React.useEffect(() => {
    try { localStorage.setItem('excludeInternalTransfersV1', String(excludeInternalTransfers)); } catch {}
  }, [excludeInternalTransfers]);

  // Runtime category rules (seeded from bootstrap, persisted to localStorage)
  const [spendRules, setSpendRules] = useState<Record<string,string[]>>(CATEGORY_KEYWORDS_BOOTSTRAP);
  const [incomeRules, setIncomeRules] = useState<Record<string,string[]>>(INCOME_KEYWORDS_BOOTSTRAP);
  React.useEffect(() => {
    try {
      const s = localStorage.getItem('spendRulesV1');
      const i = localStorage.getItem('incomeRulesV1');
      const parsedS = s ? JSON.parse(s) : null;
      const parsedI = i ? JSON.parse(i) : null;
      const isValidObj = (o:any) => o && typeof o === 'object' && Object.keys(o).length > 0;
      setSpendRules(isValidObj(parsedS) ? parsedS : CATEGORY_KEYWORDS_BOOTSTRAP);
      setIncomeRules(isValidObj(parsedI) ? parsedI : INCOME_KEYWORDS_BOOTSTRAP);
      // If nothing existed, seed localStorage
      if (!isValidObj(parsedS)) localStorage.setItem('spendRulesV1', JSON.stringify(CATEGORY_KEYWORDS_BOOTSTRAP));
      if (!isValidObj(parsedI)) localStorage.setItem('incomeRulesV1', JSON.stringify(INCOME_KEYWORDS_BOOTSTRAP));
    } catch {
      setSpendRules(CATEGORY_KEYWORDS_BOOTSTRAP);
      setIncomeRules(INCOME_KEYWORDS_BOOTSTRAP);
      try {
        localStorage.setItem('spendRulesV1', JSON.stringify(CATEGORY_KEYWORDS_BOOTSTRAP));
        localStorage.setItem('incomeRulesV1', JSON.stringify(INCOME_KEYWORDS_BOOTSTRAP));
      } catch {}
    }
  }, []);
  React.useEffect(() => { try { localStorage.setItem('spendRulesV1', JSON.stringify(spendRules)); } catch {} }, [spendRules]);
  React.useEffect(() => { try { localStorage.setItem('incomeRulesV1', JSON.stringify(incomeRules)); } catch {} }, [incomeRules]);

  function addRule(category: string, keyword: string, isIncome=false){
    const kw = normalizeToken(keyword);
    if (!kw) return;
    if (isIncome){
      setIncomeRules(prev => ({ ...prev, [category]: Array.from(new Set([...(prev[category]||[]), kw])) }));
    } else {
      setSpendRules(prev => ({ ...prev, [category]: Array.from(new Set([...(prev[category]||[]), kw])) }));
    }
  }

  function processParsedTransactions(fileName: string, txNormal: Txn[], sourceName: string) {
    if (!txNormal.length) {
      addLog(`No transactions recognized in ${fileName} [source: ${sourceName}]. See CSV Format Help below.`, 'warn');
      return;
    }
    if (detectPositiveOutflow(txNormal)) {
      const flipped = txNormal.map(t => ({ ...t, amount: -t.amount }));
      addLog(`Detected positive=outflow pattern in ${fileName}. Please confirm.`);
      enqueueSignCheck({ fileName, normal: txNormal, flipped });
      return;
    }
    setRows(curr => [...curr, ...txNormal]);
    addLog(`Accepted ${txNormal.length} transactions from ${fileName} [source: ${sourceName}].`);
  }
  function removeRule(category: string, keyword: string, isIncome=false){
    if (isIncome){
      setIncomeRules(prev => ({ ...prev, [category]: (prev[category]||[]).filter(k => k !== keyword) }));
    } else {
      setSpendRules(prev => ({ ...prev, [category]: (prev[category]||[]).filter(k => k !== keyword) }));
    }
  }
  function addCategory(name: string, isIncome=false){
    const cat = name.trim(); if (!cat) return;
    if (isIncome){ setIncomeRules(prev => (prev[cat] ? prev : { ...prev, [cat]: [] })); }
    else { setSpendRules(prev => (prev[cat] ? prev : { ...prev, [cat]: [] })); }
  }
  function resetRules(){
    setSpendRules(CATEGORY_KEYWORDS_BOOTSTRAP);
    setIncomeRules(INCOME_KEYWORDS_BOOTSTRAP);
  }
  function exportRules(){
    const data = JSON.stringify({ spendRules, incomeRules }, null, 2);
    const blob = new Blob([data], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = 'rules.json'; a.click(); URL.revokeObjectURL(url);
  }
  function importRules(file: File){
    const reader = new FileReader();
    reader.onload = e => {
      try {
        const json = JSON.parse(String(e.target?.result||'{}'));
        if (json.spendRules) setSpendRules(json.spendRules);
        if (json.incomeRules) setIncomeRules(json.incomeRules);
      } catch {}
    };
    reader.readAsText(file);
  }

  const currentPendingSignCheck = pendingSignChecks.length ? pendingSignChecks[0] : null;

  function detectPositiveOutflow(samples: Txn[]): boolean {
    const amounts = samples.map(t => t.amount).filter(a => Math.abs(a) > 0.0001);
    if (amounts.length < 6) return false;
    const positives = amounts.filter(a => a > 0);
    const negatives = amounts.filter(a => a < 0);
    if (!positives.length || !negatives.length) return false;
    const positiveShare = positives.length / amounts.length;
    const totalPos = positives.reduce((sum, val) => sum + val, 0);
    const totalNegAbs = negatives.reduce((sum, val) => sum + Math.abs(val), 0);
    return positiveShare >= 0.65 && totalPos > totalNegAbs * 0.8;
  }

  function enqueueSignCheck(entry: PendingSignCheck) {
    setPendingSignChecks(prev => [...prev, entry]);
  }

  function handleSignDecision(applyFlip: boolean) {
    setPendingSignChecks(prev => {
      if (!prev.length) return prev;
      const [current, ...rest] = prev;
      const chosen = applyFlip ? current.flipped : current.normal;
      if (chosen.length) {
        setRows(rows => [...rows, ...chosen]);
      }
      addLog(`${applyFlip ? 'Applied' : 'Skipped'} positive=outflow flip for ${current.fileName}. Added ${chosen.length} transaction(s).`);
      return rest;
    });
  }

  const overrideKey = (t: Txn) => {
    const d = t.date ? new Date(t.date) : null;
    const ymd = d ? `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}` : '';
    const amt = Number(t.amount).toFixed(2);
    return `${ymd}|${amt}|${(t.description||'').trim()}|${t.source||''}`;
  };

  function addLog(message: string, level: LogLevel = 'info'){
    const entry: UploadLog = { time: new Date(), level, message };
    setLogs(prev => [...prev, entry]);
    const prefix = `[Upload ${entry.time.toLocaleTimeString()}]`;
    if (level === 'error') console.error(prefix, message);
    else if (level === 'warn') console.warn(prefix, message);
    else console.log(prefix, message);
  }

  // Loan inputs
  const [price, setPrice] = useState(499000);
  const [downPct, setDownPct] = useState(10);
  const [rate, setRate] = useState(6.75);
  const [term, setTerm] = useState(30);
  const [taxIns, setTaxIns] = useState(520); // monthly
  const [hoa, setHoa] = useState(706);
  const [hoaGrowth, setHoaGrowth] = useState(4);
  const [pmiOn, setPmiOn] = useState(true);
  const [pmiMonthly, setPmiMonthly] = useState(200);

  const [incomeGrowth, setIncomeGrowth] = useState(3); // %/yr for projection
  // Net worth inputs
  const [nwCash, setNwCash] = useState(0);
  const [nwInvest, setNwInvest] = useState(0);
  const [nwOtherAssets, setNwOtherAssets] = useState(0);
  const [nwDebt, setNwDebt] = useState(0);
  const [nwOtherDebt, setNwOtherDebt] = useState(0);

  function parseFile(f:File){
    const defaultSource = f.name.replace(/\.[^.]+$/, '');
    const sourceName = defaultSource.trim() || 'Upload';
    addLog(`Selected file: ${f.name} (${(f as any).size ?? '?'} bytes) [source: ${sourceName}]`);
    const ext = f.name.split('.').pop()?.toLowerCase();
    if (ext === 'csv'){
      addLog('Parsing CSV with header detection and skipping empty rows…');
      Papa.parse(f, {
        header:true,
        skipEmptyLines:true,
        complete: (res) => {
          const rawRows = (res.data as any[]) || [];
          addLog(`CSV parsed: ${rawRows.length} rows. Normalizing…`);
          const tx = normalizeRecords(rawRows, sourceName);
          if ((res as any).errors?.length){
            const first = (res as any).errors[0];
            addLog(`Parser reported ${(res as any).errors.length} issue(s). Example: ${first?.message ?? first}`, 'warn');
          }
          processParsedTransactions(f.name, tx, sourceName);
        },
        error: (err) => {
          addLog(`CSV parse error: ${err?.message || String(err)}`, 'error');
        }
      });
    } else if (ext && ["xls", "xlsx"].includes(ext)){
      addLog('Reading Excel workbook…');
      const reader = new FileReader();
      reader.onload = e => {
        const wb = XLSX.read(e.target?.result, {type:'binary'});
        addLog(`Workbook loaded. Sheets: ${wb.SheetNames.length}. Using: ${wb.SheetNames[0]}`);
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, {defval: ""});
        addLog(`Extracted ${json.length} rows from sheet. Normalizing…`);
        const tx = normalizeRecords(json as any[], sourceName);
        processParsedTransactions(f.name, tx, sourceName);
      };
      reader.onerror = () => addLog('Failed to read Excel file.', 'error');
      reader.readAsBinaryString(f);
    } else {
      const msg = "Please upload a CSV or Excel file (.csv/.xls/.xlsx)";
      addLog(msg, 'warn');
      alert(msg);
    }
  }

  const txns = useMemo(() => rows.map(t => ({
    ...t,
    amount: flipSign ? -t.amount : t.amount
  })), [rows, flipSign]);

  // Categorize, apply manual overrides, then split transfers into Internal vs External by pairing across sources
  const enriched = useMemo(() => {
    const base = txns.map(t => {
      const key = overrideKey(t);
      const manualCat = overrides[key];
      const category = manualCat ?? categorizeWithRules(
        t.description,
        t.amount,
        spendRules,
        incomeRules
      );
      return { ...t, category, _manual: Boolean(manualCat) } as any;
    });
    // Build candidate lists
    const transfersIdx: number[] = [];
    for (let i=0;i<base.length;i++){
      const t = base[i];
      if (t && isTransferLike(t.description) && !t._manual) transfersIdx.push(i);
    }
    // Prepare separate positives/negatives among candidates
    const pos: number[] = [];
    const neg: number[] = [];
    for (const i of transfersIdx){
      if (base[i].amount > 0) pos.push(i); else if (base[i].amount < 0) neg.push(i);
    }
    const matchedPos = new Set<number>();
    const matchedNeg = new Set<number>();
    const dayMs = 24*3600*1000;
    const amtEq = (a:number,b:number) => Math.abs(a-b) < 0.01;
    // Greedy match: for each negative, find best positive in other source with same abs amount within 2 days
    for (const ni of neg){
      const n = base[ni];
      let bestPi = -1; let bestScore = -1;
      for (const pi of pos){
        if (matchedPos.has(pi)) continue;
        const p = base[pi];
        if (!amtEq(Math.abs(n.amount), Math.abs(p.amount))) continue;
        const dt = Math.abs(new Date(n.date).getTime() - new Date(p.date).getTime());
        if (dt > 2*dayMs) continue;
        let score = 1;
        if (n.source && p.source && n.source !== p.source) score += 2; // different accounts
        const upDesc = (n.description||"").toUpperCase();
        if (p.source && upDesc.includes(String(p.source).toUpperCase())) score += 1;
        const upDescP = (p.description||"").toUpperCase();
        if (n.source && upDescP.includes(String(n.source).toUpperCase())) score += 1;
        if (score > bestScore){ bestScore = score; bestPi = pi; }
      }
      if (bestPi >= 0){
        matchedNeg.add(ni); matchedPos.add(bestPi);
        (base[ni] as any).category = 'Transfers (Internal)';
        (base[bestPi] as any).category = 'Transfers (Internal)';
      }
    }
    // Remaining transfers considered external
    for (const i of transfersIdx){
      if ((base[i] as any).category === 'Transfers (Internal)') continue;
      (base[i] as any).category = 'Transfers (External)';
    }
    return base;
  }, [txns, overrides, spendRules, incomeRules]);
  const preview = useMemo(() => enriched.slice(0, Math.min(10, enriched.length)), [enriched]);

  // Optional: summarize by source to confirm combined view
  const bySource = useMemo(() => {
    const acc: Record<string, {count:number, income:number, outflow:number}> = {};
    for (const t of enriched) {
      const key = t.source || 'Unlabeled';
      acc[key] ||= {count:0, income:0, outflow:0};
      acc[key].count += 1;
      if (t.amount > 0) acc[key].income += t.amount; else acc[key].outflow += Math.abs(t.amount);
    }
    return acc;
  }, [enriched]);

  const monthly = useMemo(() => {
    const by: Record<string, {income:number, outflow:number, categories: Record<string, number>}> = {};
    for (const t of enriched){
      const k = monthKey(t.date);
      by[k] ||= {income:0, outflow:0, categories:{}};
      if (t.amount > 0){
        by[k].income += t.amount;
      } else {
        const amt = Math.abs(t.amount);
        const cat = (t as any).category as string;
        if (excludeInternalTransfers && cat === 'Transfers (Internal)') {
          continue;
        }
        by[k].outflow += amt;
        by[k].categories[cat] = (by[k].categories[cat]||0) + amt;
      }
    }
    return Object.entries(by).sort((a,b)=>a[0]<b[0]? -1: 1).map(([k,v])=>({month:k, ...v}));
  }, [enriched, excludeInternalTransfers]);

  const categoryTotals = useMemo(() => {
    const acc: Record<string, number> = {};
    for (const t of enriched){
      if (t.amount < 0){
        const key = (t as any).category as string;
        if (excludeInternalTransfers && key === 'Transfers (Internal)') continue;
        acc[key] = (acc[key]||0) + Math.abs(t.amount);
      }
    }
    return acc;
  }, [enriched, excludeInternalTransfers]);

  // Income estimate (net) = average of positive inflows per month
  const avgNetIncome = useMemo(() => {
    if (!monthly.length) return 0;
    const avg = monthly.reduce((s,m)=> s + m.income, 0) / monthly.length;
    return avg || 0;
  }, [monthly]);

  // Average outflow and surplus
  const avgOutflow = useMemo(() => {
    if (!monthly.length) return 0;
    return monthly.reduce((s,m)=> s + m.outflow, 0) / monthly.length;
  }, [monthly]);
  const netMonthlySurplus = useMemo(() => avgNetIncome - avgOutflow, [avgNetIncome, avgOutflow]);

  // Discretionary estimate: choose specific categories
  const DISCRETIONARY = new Set(["Dining", "Entertainment", "Shopping", "Travel"]);
  const avgDiscretionary = useMemo(() => {
    if (!monthly.length) return 0;
    const per = monthly.map(m => Object.entries(m.categories).reduce((s,[cat,amt])=> s + (DISCRETIONARY.has(cat) ? amt : 0), 0));
    return per.reduce((a,b)=>a+b,0)/per.length;
  }, [monthly]);

  // Housing model
  const loanAmt = useMemo(()=> price * (1 - downPct/100), [price, downPct]);
  const piti = useMemo(()=> mortgagePayment(loanAmt, rate/100, term) + taxIns + (pmiOn ? pmiMonthly : 0), [loanAmt, rate, term, taxIns, pmiOn, pmiMonthly]);
  const housingMonthly = useMemo(() => piti + hoa, [piti, hoa]);
  const surplusAfterHousing = useMemo(() => netMonthlySurplus - housingMonthly, [netMonthlySurplus, housingMonthly]);

  // 10-year projection with HOA growth & income growth
  const projection = useMemo(() => {
    const rows: any[] = [];
    const baseNet = avgNetIncome > 0 ? avgNetIncome : 7000; // fallback
    let homeValue = price;
    let balance = loanAmt; // static for simplicity; amortization optional extension

    for (let y=1; y<=10; y++){
      const hoaY = hoa * Math.pow(1 + hoaGrowth/100, y-1);
      const monthlyHousing = piti + hoaY;
      const netIncomeY = baseNet * Math.pow(1 + incomeGrowth/100, y-1);
      const discretionaryCap = Math.max(0, avgDiscretionary - 300); // hypothetical trimming suggestion
      const nonHousing = Math.max(0, (avgNetIncome ? (avgNetIncome - avgDiscretionary) : 3500) - 0) + discretionaryCap; // simplified
      const monthlyCashFlow = netIncomeY - (monthlyHousing + nonHousing);

      rows.push({
        Year: y,
        HOA_Monthly: parseFloat(hoaY.toFixed(2)),
        Monthly_Housing: parseFloat(monthlyHousing.toFixed(2)),
        Est_Monthly_Net_Income: parseFloat(netIncomeY.toFixed(2)),
        Est_Monthly_NonHousing: parseFloat(nonHousing.toFixed(2)),
        Monthly_Cash_Flow: parseFloat(monthlyCashFlow.toFixed(2)),
      });
    }
    return rows;
    }, [avgNetIncome, avgDiscretionary, hoa, hoaGrowth, piti, incomeGrowth, price, loanAmt]);

    // Dynamic category list from rules for coloring and UI
    const dynamicCategoryOrder = useMemo(() => {
      const spend = Object.keys(spendRules || {});
      const income = Object.keys(incomeRules || {});
      const specials = [
        'Transfers (Internal)',
        'Transfers (External)'
      ];
      const full = [...spend, ...income.filter(c=>!spend.includes(c)), ...specials, 'Other'];
      return Array.from(new Set(full));
    }, [spendRules, incomeRules]);

    const colors = [
      "#2563eb", // blue-600
      "#10b981", // emerald-500
      "#f59e0b", // amber-500
      "#ef4444", // red-500
      "#8b5cf6", // violet-500
      "#14b8a6", // teal-500
      "#f97316", // orange-500
      "#64748b", // slate-500
      "#22c55e", // green-500
      "#ec4899", // pink-500
      "#06b6d4", // cyan-500
      "#a855f7", // purple-500
    ];
    const CATEGORY_COLORS: Record<string, string> = dynamicCategoryOrder.reduce((acc, cat, i) => {
      acc[cat] = colors[i % colors.length];
      return acc;
    }, {} as Record<string, string>);

  // Custom Sankey renderers for colored nodes/links
  const CustomSankeyNode = (props: any) => {
    const { x, y, width, height, payload } = props;
    const fill = payload?.color || '#94a3b8';
    const stroke = '#cbd5e1';
    const labelX = x + width + 6;
    const labelY = y + Math.max(1, height) / 2;
    return (
      <g onClick={() => handleNodeClick(payload)} style={{ cursor: 'pointer' }}>
        <rect x={x} y={y} width={width} height={Math.max(1, height)} fill={fill} stroke={stroke} rx={2} ry={2} />
        {payload?.name && (
          <text x={labelX} y={labelY} dy="0.35em" fontSize={12} fill="#334155">
            {payload.name}
          </text>
        )}
      </g>
    );
  };

  const CustomSankeyLink = (props: any) => {
    const { sourceX, sourceY, targetX, targetY, linkWidth, payload } = props;
    const c1 = sourceX + Math.abs(targetX - sourceX) * 0.4;
    const c2 = targetX - Math.abs(targetX - sourceX) * 0.4;
    const d = `M${sourceX},${sourceY} C ${c1},${sourceY} ${c2},${targetY} ${targetX},${targetY}`;
    const stroke = payload?.color || '#94a3b8';
    return (
      <path d={d} onClick={() => handleLinkClick(payload)} style={{ cursor: 'pointer' }} fill="none" stroke={stroke} strokeWidth={Math.max(1, linkWidth)} strokeOpacity={0.5} />
    );
  };

  // Shared flow slices for alternate visualizations (month/account filters + toggle respected)
  const flowSlices = useMemo(() => {
    const inRange = (d: Date) => {
      if (!sankeyStartMonth && !sankeyEndMonth) return true;
      const ym = d.getFullYear() * 100 + (d.getMonth() + 1);
      const startYm = sankeyStartMonth ? parseInt(sankeyStartMonth.replace('-', '')) : -Infinity;
      const endYm = sankeyEndMonth ? parseInt(sankeyEndMonth.replace('-', '')) : Infinity;
      return ym >= startYm && ym <= endYm;
    };
    const filtered = enriched.filter(t => inRange(t.date) && (selectedAccounts.length === 0 || selectedAccounts.includes(t.source || 'Unlabeled')));
    const incomeLinks: Array<{from:string,to:string,value:number}> = [];
    const outLinks: Array<{from:string,to:string,value:number}> = [];
    const incomeCatsSet = new Set<string>();
    const expenseCatsSet = new Set<string>();
    const accountsSet = new Set<string>();
    const accum = (arr: any[], from:string,to:string,val:number) => {
      const f = arr.find(x => x.from===from && x.to===to); if (f) f.value += val; else arr.push({from,to,value:val});
    };
    for (const t of filtered){
      const acc = t.source || 'Unlabeled';
      accountsSet.add(acc);
      const cat = (t as any).category || '';
      if (t.amount > 0 && !['Transfers','Transfers (Internal)','Transfers (External)'].includes(cat)){
        const c = cat || 'Other Income'; incomeCatsSet.add(c); accum(incomeLinks, c, acc, t.amount);
      } else if (t.amount < 0){
        if (excludeInternalTransfers && cat === 'Transfers (Internal)') continue;
        const c = cat || 'Other'; expenseCatsSet.add(c); accum(outLinks, acc, c, Math.abs(t.amount));
      }
    }
    // Build netted internal transfers between accounts
    const transfers = filtered.filter(t => (t as any).category === 'Transfers (Internal)');
    const pos:number[]=[]; const neg:number[]=[]; transfers.forEach((t,i)=>{ if (t.amount>0) pos.push(i); else if (t.amount<0) neg.push(i);});
    const matchedP=new Set<number>(); const dayMs=24*3600*1000; const amtEq=(a:number,b:number)=> Math.abs(a-b)<0.01;
    const transferPairs: Array<{from:string,to:string,value:number}> = [];
    for (const ni of neg){
      const n = transfers[ni]; let best=-1,score=-1;
      for (const pi of pos){ if (matchedP.has(pi)) continue; const p=transfers[pi]; if(!amtEq(Math.abs(n.amount),Math.abs(p.amount))) continue; const dt=Math.abs(+n.date-+p.date); if(dt>2*dayMs) continue; const sc=(n.source!==p.source)?2:0; if(sc>score){score=sc; best=pi;} }
      if (best>=0){ matchedP.add(best); transferPairs.push({ from: n.source||'Unlabeled', to: transfers[best].source||'Unlabeled', value: Math.abs(n.amount)}); }
    }
    // net pair directions
    const pairMap = new Map<string, number>();
    for (const l of transferPairs){ const a=l.from, b=l.to; if(a===b) continue; const key=a<b?`${a}|${b}`:`${b}|${a}`; const signed=a<b?l.value:-l.value; pairMap.set(key,(pairMap.get(key)||0)+signed); }
    const transferNet: Array<{from:string,to:string,value:number}> = [];
    for (const [key,net] of pairMap.entries()){ if(Math.abs(net)<0.01) continue; const [a,b]=key.split('|'); const from=net>0?a:b; const to=net>0?b:a; transferNet.push({from,to,value:Math.abs(net)}); }
    return {
      accounts: Array.from(accountsSet),
      incomeCats: Array.from(incomeCatsSet),
      expenseCats: Array.from(expenseCatsSet),
      incomeLinks,
      outLinks,
      transferNet,
    };
  }, [enriched, sankeyStartMonth, sankeyEndMonth, selectedAccounts, excludeInternalTransfers]);

  // Chord diagram for internal transfers between accounts
  const TransfersChord = ({ width = 600, height = 600 }: { width?: number; height?: number }) => {
    const { accounts, transferNet } = flowSlices;
    // Compute totals per account to size arcs
    const totalPerAcc = new Map<string, number>();
    let grand = 0;
    transferNet.forEach(l => {
      totalPerAcc.set(l.from, (totalPerAcc.get(l.from) || 0) + l.value);
      totalPerAcc.set(l.to, (totalPerAcc.get(l.to) || 0) + l.value);
      grand += l.value;
    });
    const accs = accounts.filter(a => (totalPerAcc.get(a) || 0) > 0);
    if (!grand || accs.length === 0) {
      return <div className="text-sm text-slate-500">No internal transfers in range.</div>;
    }

    const cx = width / 2;
    const cy = height / 2;
    const R = Math.min(width, height) / 2 - 30;
    let angle = -Math.PI / 2;
    const arcInfo: Record<string, { start: number; end: number }> = {};
    accs.forEach(a => {
      const frac = (totalPerAcc.get(a) || 0) / grand;
      const span = 2 * Math.PI * frac;
      arcInfo[a] = { start: angle, end: angle + span };
      angle += span;
    });
    const toXY = (ang: number) => ({ x: cx + R * Math.cos(ang), y: cy + R * Math.sin(ang) });
    const strokeScale = (v: number) => Math.max(1, (v / grand) * 20);

    return (
      <svg viewBox={`0 0 ${width} ${height}`} width="100%" height="100%">
        {accs.map(a => {
          const arc = arcInfo[a];
          const p1 = toXY(arc.start);
          const p2 = toXY(arc.end);
          const largeArc = (arc.end - arc.start) > Math.PI ? 1 : 0;
          const d = `M ${p1.x} ${p1.y} A ${R} ${R} 0 ${largeArc} 1 ${p2.x} ${p2.y}`;
          const mid = toXY((arc.start + arc.end) / 2);
          return (
            <g key={a}>
              <path d={d} stroke="#64748b" strokeWidth={6} fill="none" />
              <text x={mid.x} y={mid.y} dy="-4" fontSize={11} textAnchor="middle" fill="#334155">{a}</text>
            </g>
          );
        })}
        {transferNet.map((l, i) => {
          if (!arcInfo[l.from] || !arcInfo[l.to]) return null;
          const midA = (arcInfo[l.from].start + arcInfo[l.from].end) / 2;
          const midB = (arcInfo[l.to].start + arcInfo[l.to].end) / 2;
          const a = toXY(midA);
          const b = toXY(midB);
          const d = `M ${a.x} ${a.y} Q ${cx} ${cy} ${b.x} ${b.y}`;
          const w = strokeScale(l.value);
          const title = `${l.from} → ${l.to}: ${fmt(l.value)}`;
          return (
            <path key={i} d={d} stroke="#3b82f6" strokeWidth={w} strokeOpacity={0.45} fill="none">
              <title>{title}</title>
            </path>
          );
        })}
      </svg>
    );
  };

  // Build Sankey data: Income -> Cash -> Categories (+ Net Change/Shortfall)
  // Three-tier Sankey: income (left) -> accounts (middle) -> expenses (right) + inter-account transfer links
  const sankeyData = useMemo(() => {
    // filter by month range if set
    const inRange = (d: Date) => {
      if (!sankeyStartMonth && !sankeyEndMonth) return true;
      const ym = d.getFullYear() * 100 + (d.getMonth() + 1);
      const startYm = sankeyStartMonth ? parseInt(sankeyStartMonth.replace('-', '')) : -Infinity;
      const endYm = sankeyEndMonth ? parseInt(sankeyEndMonth.replace('-', '')) : Infinity;
      return ym >= startYm && ym <= endYm;
    };
    const filteredAll = enriched.filter(t => inRange(t.date) && (selectedAccounts.length === 0 || selectedAccounts.includes(t.source || 'Unlabeled')));

    // income by category and account
    const incomeByCatAcc = new Map<string, number>(); // key = cat||Other Income
    const incomeByCatAccLinks: Array<{from:string, to:string, value:number}> = [];
    const accumLink = (arr: Array<{from:string,to:string,value:number}>, from:string, to:string, val:number) => {
      const f = arr.find(x => x.from===from && x.to===to);
      if (f) f.value += val; else arr.push({from, to, value: val});
    };
    for (const t of filteredAll) {
      const cat = (t as any).category;
      const acc = t.source || 'Unlabeled';
      if (t.amount > 0 && !['Transfers','Transfers (Internal)','Transfers (External)'].includes(cat)){
        const incCat = cat || 'Other Income';
        incomeByCatAcc.set(incCat, (incomeByCatAcc.get(incCat)||0) + t.amount);
        accumLink(incomeByCatAccLinks, incCat, acc, t.amount);
      }
    }

    // outflows by account to expense category (or external transfers)
    const outByAccCat: Array<{from:string, to:string, value:number, cat:string}> = [];
    for (const t of filteredAll){
      if (t.amount < 0){
        const cat = (t as any).category || 'Other';
        if (excludeInternalTransfers && cat === 'Transfers (Internal)') continue;
        const acc = t.source || 'Unlabeled';
        accumLink(outByAccCat as any, acc, cat, Math.abs(t.amount));
      }
    }

    // internal transfers between accounts: rebuild pairs from filteredAll
    const transfers = filteredAll.filter(t => (t as any).category === 'Transfers (Internal)');
    const posIdx: number[] = []; const negIdx: number[] = [];
    transfers.forEach((t, i) => { if (t.amount > 0) posIdx.push(i); else if (t.amount < 0) negIdx.push(i); });
    const matchedP = new Set<number>(); const matchedN = new Set<number>();
    const dayMs = 24*3600*1000; const amtEq = (a:number,b:number)=> Math.abs(a-b) < 0.01;
    const transferLinks: Array<{from:string,to:string,value:number}> = [];
    for (const ni of negIdx){
      const n = transfers[ni];
      let bestPi = -1; let bestScore = -1;
      for (const pi of posIdx){
        if (matchedP.has(pi)) continue;
        const p = transfers[pi];
        if (!amtEq(Math.abs(n.amount), Math.abs(p.amount))) continue;
        const dt = Math.abs(new Date(n.date).getTime() - new Date(p.date).getTime());
        if (dt > 2*dayMs) continue;
        let score = 1; if ((n.source||'') !== (p.source||'')) score += 2;
        if (score > bestScore){ bestScore = score; bestPi = pi; }
      }
      if (bestPi >= 0){
        matchedN.add(ni); matchedP.add(bestPi);
        const from = n.source || 'Unlabeled';
        const to = transfers[bestPi].source || 'Unlabeled';
        accumLink(transferLinks, from, to, Math.abs(n.amount));
      }
    }

    // Prepare nodes in three tiers
    const incomeCats = Array.from(incomeByCatAcc.keys());
    const accounts = Array.from(new Set(filteredAll.map(t => t.source || 'Unlabeled')));
    const expenseCats = Array.from(new Set(outByAccCat.map(x => x.to)));

    type Node = { name:string; color?:string };
    const nodes: Array<Node> = [];
    const nodeIndex: Record<string, number> = {};
    const keyOf = (type: 'inc'|'acc'|'exp', name: string) => `${type}:${name}`;
    const addNode = (type: 'inc'|'acc'|'exp', name: string, color?: string) => {
      const key = keyOf(type, name);
      if (nodeIndex[key] !== undefined) return nodeIndex[key];
      const idx = nodes.length;
      nodes.push({ name, color });
      nodeIndex[key] = idx;
      return idx;
    };

    // add nodes by tier
    incomeCats.forEach(c => addNode('inc', c, CATEGORY_COLORS[c] || '#16a34a'));
    accounts.forEach(a => addNode('acc', a, '#94a3b8'));
    expenseCats.forEach(c => addNode('exp', c, CATEGORY_COLORS[c] || '#ef4444'));

    const links: Array<{ source: number; target: number; value: number; color?: string }> = [];
    // income -> accounts
    incomeByCatAccLinks.forEach(l => {
      const s = nodeIndex[keyOf('inc', l.from)];
      const t = nodeIndex[keyOf('acc', l.to)];
      if (s!==undefined && t!==undefined) links.push({ source: s, target: t, value: l.value, color: CATEGORY_COLORS[l.from] || '#16a34a' });
    });
    // account -> expenses
    outByAccCat.forEach(l => {
      const s = nodeIndex[keyOf('acc', l.from)];
      const t = nodeIndex[keyOf('exp', l.to)];
      if (s!==undefined && t!==undefined) links.push({ source: s, target: t, value: l.value, color: CATEGORY_COLORS[l.to] || '#ef4444' });
    });
    // transfers between accounts (net directional to avoid cycles)
    const pairMap = new Map<string, number>();
    for (const l of transferLinks){
      const a = l.from; const b = l.to;
      if (a === b) continue;
      const key = a < b ? `${a}|${b}` : `${b}|${a}`;
      const signed = a < b ? l.value : -l.value; // accumulate sign by canonical order
      pairMap.set(key, (pairMap.get(key)||0) + signed);
    }
    for (const [key, net] of pairMap.entries()){
      if (Math.abs(net) < 0.01) continue;
      const [a,b] = key.split('|');
      const from = net > 0 ? a : b;
      const to = net > 0 ? b : a;
      const s = nodeIndex[keyOf('acc', from)];
      const t = nodeIndex[keyOf('acc', to)];
      if (s!==undefined && t!==undefined) links.push({ source: s, target: t, value: Math.abs(net), color: '#3b82f6' });
    }

    return { nodes, links } as any;
  }, [enriched, sankeyStartMonth, sankeyEndMonth, excludeInternalTransfers, selectedAccounts]);

  // Drilldown handlers
  function handleNodeClick(payload: any){
    if (!payload?.name) return;
    const name = payload.name as string;
    // Build drilldown based on node type guess: if it's one of accounts, or in incomeCats/expenseCats
    const monthIn = (d: Date) => {
      if (!sankeyStartMonth && !sankeyEndMonth) return true;
      const ym = d.getFullYear() * 100 + (d.getMonth()+1);
      const startYm = sankeyStartMonth ? parseInt(sankeyStartMonth.replace('-', '')) : -Infinity;
      const endYm = sankeyEndMonth ? parseInt(sankeyEndMonth.replace('-', '')) : Infinity;
      return ym >= startYm && ym <= endYm;
    };
    const tx = enriched.filter(t => monthIn(t.date));
    let rows: Array<{label:string, amount:number}> = [];
    if (tx.some(t => (t.source||'Unlabeled') === name)){
      // account node
      const acc = name;
      const inMap = new Map<string, number>();
      const outMap = new Map<string, number>();
      for (const t of tx){
        if ((t.source||'Unlabeled') !== acc) continue;
        if (t.amount > 0 && !['Transfers','Transfers (Internal)','Transfers (External)'].includes((t as any).category)){
          const k = (t as any).category || 'Other Income'; inMap.set(k, (inMap.get(k)||0) + t.amount);
        } else if (t.amount < 0){
          const k = (t as any).category || 'Other'; outMap.set(k, (outMap.get(k)||0) + Math.abs(t.amount));
        }
      }
      rows = [
        ...Array.from(inMap.entries()).map(([k,v])=>({label:`Income: ${k}`, amount:v})),
        ...Array.from(outMap.entries()).map(([k,v])=>({label:`Outflow: ${k}`, amount:v})),
      ].sort((a,b)=> b.amount - a.amount).slice(0,20);
      setDrill({ title: `Account: ${acc}`, rows });
    } else if (CATEGORY_ORDER.includes(name)){
      // income or expense category
      const cat = name;
      const map = new Map<string, number>();
      for (const t of tx){
        if ((t as any).category === cat){
          const acc = t.source || 'Unlabeled';
          const val = t.amount > 0 ? t.amount : Math.abs(t.amount);
          map.set(acc, (map.get(acc)||0) + val);
        }
      }
      rows = Array.from(map.entries()).map(([k,v])=>({label:k, amount:v})).sort((a,b)=> b.amount-a.amount).slice(0,20);
      setDrill({ title: `Category: ${cat}`, rows });
    }
  }
  function handleLinkClick(payload: any){
    if (!payload) return;
    const s = payload.source?.name; const t = payload.target?.name; const color = payload.color;
    const monthIn = (d: Date) => {
      if (!sankeyStartMonth && !sankeyEndMonth) return true;
      const ym = d.getFullYear() * 100 + (d.getMonth()+1);
      const startYm = sankeyStartMonth ? parseInt(sankeyStartMonth.replace('-', '')) : -Infinity;
      const endYm = sankeyEndMonth ? parseInt(sankeyEndMonth.replace('-', '')) : Infinity;
      return ym >= startYm && ym <= endYm;
    };
    const tx = enriched.filter(t => monthIn(t.date));
    const rows: Array<{label:string, amount:number}> = [];
    let total = 0;
    for (const tr of tx){
      const acc = tr.source || 'Unlabeled';
      const cat = (tr as any).category || '';
      if (tr.amount > 0){
                        if (dynamicCategoryOrder.includes(s) && acc === t) { total += tr.amount; }
      } else {
        if (acc === s && dynamicCategoryOrder.includes(t) && cat === t){ total += Math.abs(tr.amount); }
      }
    }
    rows.push({label: `${s} → ${t}`, amount: total});
    setDrill({ title: `Flow: ${s} → ${t}`, rows });
  }

  return (
    <div className="min-h-screen p-4 md:p-8 bg-slate-50">
      <div className="max-w-6xl mx-auto grid gap-6">
        <header className="flex items-center justify-between">
          <h1 className="text-2xl md:text-3xl font-semibold">Affordability Analyzer</h1>
          <div className="text-sm text-slate-500">Upload transactions → categorize → model loan affordability</div>
        </header>

        {section === 'settings' && (
          <>
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6 space-y-3">
              <div className="font-medium">Analysis Settings</div>
              <div className="flex flex-col gap-3 text-sm">
                <label className="inline-flex items-center gap-2">
                  <input id="flip" type="checkbox" className="h-4 w-4" checked={flipSign} onChange={()=>setFlipSign(v=>!v)} />
                  <span>My CSV uses positive = outflow</span>
                </label>
                <label className="inline-flex items-center gap-2">
                  <input id="exint" type="checkbox" className="h-4 w-4" checked={excludeInternalTransfers} onChange={()=> setExcludeInternalTransfers(v=>!v)} />
                  <span>Exclude Transfers (Internal) in budgets</span>
                </label>
              </div>
            </CardContent>
          </Card>
        
          <Card className="shadow-sm mt-4">
            <CardContent className="p-4 md:p-6 space-y-4">
              <div className="flex items-center justify-between">
                <div className="font-medium">Category Rules</div>
                <div className="flex items-center gap-2">
                  <Button variant="outline" onClick={exportRules}>Export</Button>
                  <label className="inline-flex items-center gap-2 cursor-pointer text-sm">
                    <span>Import</span>
                    <input type="file" accept="application/json" className="hidden" onChange={(e)=>{ const f=e.target.files?.[0]; if (f) importRules(f); }}/>
                  </label>
                  <Button variant="outline" onClick={resetRules}>Reset</Button>
                </div>
              </div>
              <div className="grid md:grid-cols-2 gap-6">
                <div>
                  <div className="text-sm font-medium mb-2">Income Categories</div>
                  <div className="space-y-3">
                    {Object.keys(incomeRules).map(cat => (
                      <div key={cat} className="border rounded-md p-3 bg-white">
                        <div className="text-sm font-medium mb-2">{cat}</div>
                        <div className="flex flex-wrap gap-2 mb-2">
                          {(incomeRules[cat]||[]).map((kw,i)=> (
                            <span key={i} className="inline-flex items-center gap-1 rounded bg-slate-200 px-2 py-0.5 text-xs">
                              {kw}
                              <button className="text-slate-600" onClick={()=> removeRule(cat, kw, true)}>×</button>
                            </span>
                          ))}
                          {(incomeRules[cat]||[]).length===0 && <span className="text-xs text-slate-500">No rules yet</span>}
                        </div>
                        <div className="flex items-center gap-2">
                          <Input placeholder="Add keyword (e.g., PAYROLL)" onKeyDown={e=>{ if (e.key==='Enter'){ addRule(cat, (e.target as HTMLInputElement).value, true); (e.target as HTMLInputElement).value=''; }}} />
                          <Button variant="outline" onClick={(e)=>{ const input = (e.currentTarget.previousSibling as HTMLInputElement); if (input && input.value) { addRule(cat, input.value, true); input.value=''; }}}>Add</Button>
                        </div>
                      </div>
                    ))}
                    <div className="border rounded-md p-3 bg-white">
                      <div className="text-sm font-medium mb-2">Add Income Category</div>
                      <div className="flex items-center gap-2">
                        <Input placeholder="Category name" id="newIncomeCat" />
                        <Button variant="outline" onClick={()=>{ const el = document.getElementById('newIncomeCat') as HTMLInputElement; if (el && el.value) { addCategory(el.value, true); el.value=''; } }}>Add</Button>
                      </div>
                    </div>
                  </div>
                </div>
                <div>
                  <div className="text-sm font-medium mb-2">Spending Categories</div>
                  <div className="space-y-3">
                    {Object.keys(spendRules).map(cat => (
                      <div key={cat} className="border rounded-md p-3 bg-white">
                        <div className="text-sm font-medium mb-2">{cat}</div>
                        <div className="flex flex-wrap gap-2 mb-2">
                          {(spendRules[cat]||[]).map((kw,i)=> (
                            <span key={i} className="inline-flex items-center gap-1 rounded bg-slate-200 px-2 py-0.5 text-xs">
                              {kw}
                              <button className="text-slate-600" onClick={()=> removeRule(cat, kw, false)}>×</button>
                            </span>
                          ))}
                          {(spendRules[cat]||[]).length===0 && <span className="text-xs text-slate-500">No rules yet</span>}
                        </div>
                        <div className="flex items-center gap-2">
                          <Input placeholder="Add keyword (e.g., SAFEWAY)" onKeyDown={e=>{ if (e.key==='Enter'){ addRule(cat, (e.target as HTMLInputElement).value, false); (e.target as HTMLInputElement).value=''; }}} />
                          <Button variant="outline" onClick={(e)=>{ const input = (e.currentTarget.previousSibling as HTMLInputElement); if (input && input.value) { addRule(cat, input.value, false); input.value=''; }}}>Add</Button>
                        </div>
                      </div>
                    ))}
                    <div className="border rounded-md p-3 bg-white">
                      <div className="text-sm font-medium mb-2">Add Spending Category</div>
                      <div className="flex items-center gap-2">
                        <Input placeholder="Category name" id="newSpendCat" />
                        <Button variant="outline" onClick={()=>{ const el = document.getElementById('newSpendCat') as HTMLInputElement; if (el && el.value) { addCategory(el.value, false); el.value=''; } }}>Add</Button>
                      </div>
                    </div>
                  </div>
                </div>
              </div>
              <div className="text-xs text-slate-500">Rules are saved in your browser (localStorage). Changes recalculate all metrics and charts immediately.</div>
            </CardContent>
          </Card>
          </>
        )}

        {section === 'accounts' && (<>
        {/* Upload */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="text-base font-medium mb-3">Upload files for analysis</div>
            <div className="grid md:grid-cols-3 gap-4 items-end">
              <div className="md:col-span-2">
                <Label className="mb-2 block">Upload CSV / Excel (select multiple files to combine)</Label>
                <div className="flex items-center gap-2">
                  <Input type="file" multiple accept=".csv, .xls, .xlsx" onChange={(e)=>{
                    const list = e.target.files;
                    if (list && list.length) {
                      Array.from(list).forEach(parseFile);
                    }
                  }} />
                  <Button variant="outline" size="icon" title="CSV format help" aria-label="CSV format help" onClick={()=> setShowHelp(true)}>
                    <HelpCircle size={18} />
                  </Button>
                </div>
                <div className="mt-2 text-xs text-slate-500 flex items-center gap-2"><Upload size={14}/> For PDFs, convert to CSV/Excel first.</div>
              </div>
              <div className="text-xs text-slate-500">
                Files are processed immediately after selection. Use Settings → Analysis Settings to adjust sign conventions and transfer handling.
              </div>
            </div>

            {/* Upload logs (collapsible) */}
            <div className="mt-4">
              <button type="button" className="flex items-center gap-2 text-sm font-medium" onClick={()=> setLogsOpen(v=>!v)}>
                {logsOpen ? <ChevronDown size={16}/> : <ChevronRight size={16}/>} Upload & Parsing Logs
                {logs.length > 0 && (
                  <span className="ml-2 rounded bg-slate-200 px-1.5 py-0.5 text-[10px] text-slate-700">{logs.length}</span>
                )}
              </button>
              {logsOpen && (
                <div className="mt-2 max-h-40 overflow-auto rounded-md border bg-white">
                  <ul className="text-xs divide-y">
                    {logs.length === 0 && (
                      <li className="p-2 text-slate-500">No logs yet. Choose a CSV or Excel file to see progress here.</li>
                    )}
                    {logs.map((l, i) => (
                      <li key={i} className="p-2">
                        <span className="text-slate-500 mr-2">{l.time.toLocaleTimeString()}</span>
                        <span className={
                          l.level === 'error' ? 'text-red-600' : l.level === 'warn' ? 'text-amber-600' : 'text-slate-700'
                        }>
                          {l.message}
                        </span>
                      </li>
                    ))}
                  </ul>
                </div>
              )}
            </div>
          </CardContent>
        </Card>
        </>)}

        {/* CSV Format Help Modal */}
        {showHelp && (
          <div className="fixed inset-0 z-50 grid place-items-center bg-black/30 p-4" role="dialog" aria-modal="true">
            <div className="w-[min(90vw,720px)] max-h-[80vh] overflow-auto rounded-md bg-white text-slate-900 shadow-lg">
              <div className="flex items-center justify-between border-b px-4 py-3">
                <div className="font-medium">CSV Format Help</div>
                <button className="rounded p-1 text-slate-600 hover:bg-slate-100" aria-label="Close" onClick={()=> setShowHelp(false)}>
                  <X size={16} />
                </button>
              </div>
              <div className="space-y-2 p-4">
                <p className="text-sm text-slate-700">
                  The importer auto-detects common column names. For best results, use a header row with columns similar to:
                </p>
                <ul className="list-disc pl-6 text-sm text-slate-800">
                  <li><strong>Date</strong> — e.g. Date, Transaction Date, Posted, Post Date (supports MM/DD/YYYY or MM-DD-YYYY)</li>
                  <li><strong>Description</strong> — e.g. Description, Merchant, Name, Details</li>
                  <li><strong>Amount</strong> — single Amount column, or separate <strong>Debit</strong>/<strong>Credit</strong> columns. If Debit/Credit are present, the app computes <code>Amount = Credit - Debit</code> (so debits are negative, credits positive).</li>
                </ul>
                <div className="text-xs text-slate-600">Example:</div>
                <pre className="text-xs bg-slate-100 p-3 rounded-md overflow-auto"><code>{`Date,Description,Amount
2024-08-01,ACME PAYROLL,5250.00
2024-08-02,SAFEWAY,-123.45
2024-08-03,RENT,-2500.00
`}</code></pre>
                <p className="text-xs text-slate-600">
                  If nothing happens after uploading: ensure a header row exists, commas are used as separators, dates are parseable (YYYY-MM-DD or MM/DD/YYYY), and there are no password protections for spreadsheets.
                </p>
              </div>
            </div>
          </div>
        )}

        {/* Account Summary (combined from all sources) */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="font-medium mb-2">Accounts Summary</div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead className="text-slate-500">
                  <tr>
                    <th className="text-left py-2 pr-3">Source</th>
                    <th className="text-right py-2 pr-3">Transactions</th>
                    <th className="text-right py-2 pr-3">Income (sum)</th>
                    <th className="text-right py-2">Outflow (sum)</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {Object.keys(bySource).length === 0 ? (
                    <tr><td colSpan={4} className="py-3 text-slate-500">No accounts uploaded yet.</td></tr>
                  ) : (
                    Object.entries(bySource).map(([src, v]) => (
                      <tr key={src}>
                        <td className="py-2 pr-3">{src}</td>
                        <td className="py-2 pr-3 text-right">{v.count}</td>
                        <td className="py-2 pr-3 text-right">{fmt(v.income)}</td>
                        <td className="py-2 text-right">{fmt(v.outflow)}</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </CardContent>
        </Card>

        {section === 'accounts' && (<>
        {/* Reclassify Transactions */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6 space-y-3">
            <div className="font-medium">Reclassify Transactions</div>
            <div className="grid md:grid-cols-3 gap-3 items-end">
              <div className="md:col-span-2">
                <Label className="mb-1 block">Filter by description</Label>
                <Input placeholder="Type to filter (e.g., VERIZON, PG&E, TRANSFER)" value={reclassQuery} onChange={e=> setReclassQuery(e.target.value)} />
              </div>
              <div className="text-xs text-slate-500">Select a category to override. Overrides are saved locally and applied on future uploads.</div>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead className="text-slate-500">
                  <tr>
                    <th className="text-left py-2 pr-3">Date</th>
                    <th className="text-left py-2 pr-3">Description</th>
                    <th className="text-right py-2 pr-3">Amount</th>
                    <th className="text-left py-2 pr-3">Current Category</th>
                    <th className="text-left py-2">Set Override</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {enriched
                    .filter(t => !reclassQuery || (t.description||'').toLowerCase().includes(reclassQuery.toLowerCase()))
                    .slice(0, reclassLimit)
                    .map((t,i) => {
                      const key = overrideKey(t as any);
                      const manual = overrides[key];
                      return (
                        <tr key={i}>
                          <td className="py-2 pr-3">{t.date ? new Date(t.date).toLocaleDateString() : ''}</td>
                          <td className="py-2 pr-3">{t.description}</td>
                          <td className="py-2 pr-3 text-right">{fmt(t.amount)}</td>
                          <td className="py-2 pr-3">{(t as any).category}{manual ? <span className="ml-2 rounded bg-amber-100 text-amber-700 px-1 text-[10px]">overridden</span> : null}</td>
                          <td className="py-2">
                            <select
                              className="border rounded-md px-2 py-1 text-sm"
                              value={manual ?? ''}
                              onChange={e => {
                                const v = e.target.value;
                                if (!v) {
                                  // Clear manual override; rules still apply
                                  setOverrides(prev => { const next = { ...prev }; delete next[key]; return next; });
                                  return;
                                }
                                // 1) Add the full Description as a keyword to the chosen category's rules
                                //    This reclassifies all transactions with the same description dynamically.
                                const isIncome = t.amount > 0;
                                addRule(v, t.description || '', isIncome);
                                // 2) Also set a per-row override so the dropdown reflects the selection immediately
                                setOverrides(prev => ({ ...prev, [key]: v }));
                              }}
                            >
                              <option value="">Auto (by rules)</option>
                              {dynamicCategoryOrder.map(c => (
                                <option key={c} value={c}>{c}</option>
                              ))}
                            </select>
                          </td>
                        </tr>
                      )
                    })}
                </tbody>
              </table>
            </div>
            <div className="flex justify-end">
              {enriched.filter(t => !reclassQuery || (t.description||'').toLowerCase().includes(reclassQuery.toLowerCase())).length > reclassLimit && (
                <Button variant="outline" onClick={()=> setReclassLimit(n => n + 30)}>Show more</Button>
              )}
            </div>
          </CardContent>
        </Card>
        </>)}

        {section === 'accounts' && (<>
        {/* Parsed Rows Preview */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="flex items-center justify-between mb-3">
              <div className="font-medium">Preview (first {preview.length} of {enriched.length})</div>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead className="text-slate-500">
                  <tr>
                    <th className="text-left py-2 pr-3">Date</th>
                    <th className="text-left py-2 pr-3">Description</th>
                    <th className="text-right py-2 pr-3">Amount</th>
                    <th className="text-left py-2">Category</th>
                    <th className="text-left py-2">Source</th>
                  </tr>
                </thead>
                <tbody className="divide-y">
                  {preview.length === 0 ? (
                    <tr>
                      <td className="py-3 text-slate-500" colSpan={5}>No transactions parsed yet.</td>
                    </tr>
                  ) : (
                    preview.map((t, i) => (
                      <tr key={i}>
                        <td className="py-2 pr-3">{t.date ? new Date(t.date).toLocaleDateString() : ''}</td>
                        <td className="py-2 pr-3">{t.description}</td>
                        <td className="py-2 pr-3 text-right">{fmt(t.amount)}</td>
                        <td className="py-2">{(t as any).category}</td>
                        <td className="py-2">{t.source || 'Unlabeled'}</td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </CardContent>
        </Card>
        </>)}

        {section === 'accounts' && (<>
        {/* Summary */}
        <div className="grid md:grid-cols-4 gap-4">
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="text-slate-600 text-sm">Imported Transactions</div>
              <div className="text-2xl font-semibold">{enriched.length}</div>
            </CardContent>
          </Card>
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="text-slate-600 text-sm">Avg Monthly Net Inflows</div>
              <div className="text-2xl font-semibold">{fmt(avgNetIncome)}</div>
            </CardContent>
          </Card>
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="text-slate-600 text-sm">Avg Monthly Outflows</div>
              <div className="text-2xl font-semibold">{fmt(avgOutflow)}</div>
            </CardContent>
          </Card>
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="text-slate-600 text-sm">Net Monthly Surplus</div>
              <div className={`text-2xl font-semibold ${netMonthlySurplus >= 0 ? 'text-emerald-600' : 'text-red-600'}`}>{fmt(netMonthlySurplus)}</div>
            </CardContent>
          </Card>
        </div>
        </>)}

{/* Cashflow & Affordability Summary */}
        {(section === 'accounts' || section === 'loans') && (
        <div className="grid md:grid-cols-3 gap-4">
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="text-slate-600 text-sm">Avg Monthly Outflows</div>
              <div className="text-2xl font-semibold">{fmt(avgOutflow)}</div>
            </CardContent>
          </Card>
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="text-slate-600 text-sm">Net Monthly Surplus</div>
              <div className={`text-2xl font-semibold ${netMonthlySurplus >= 0 ? 'text-emerald-600' : 'text-red-600'}`}>{fmt(netMonthlySurplus)}</div>
            </CardContent>
          </Card>
          {section === 'loans' && (
          <Card className="shadow-sm">
            <CardContent className="p-4 md:p-6">
              <div className="flex items-center justify-between">
                <div className="text-slate-600 text-sm">Loan Affordability</div>
                {surplusAfterHousing >= 0 ? <CheckCircle2 className="text-emerald-600" size={20}/> : <XCircle className="text-red-600" size={20}/>}            
              </div>
              <div className="mt-1 text-sm">Housing Payment (PITI + HOA)</div>
              <div className="text-lg font-semibold">{fmt(housingMonthly)}</div>
              <div className="mt-1 text-sm">Surplus After Housing</div>
              <div className={`text-lg font-semibold ${surplusAfterHousing >= 0 ? 'text-emerald-600' : 'text-red-600'}`}>{fmt(surplusAfterHousing)}</div>
            </CardContent>
          </Card>
          )}
        </div>
        )}

{/* Monthly income vs outflow */}
        {section === 'reports' && (
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="flex items-center gap-2 mb-4"><TrendingUp size={18}/><div className="font-medium">Monthly Income vs. Outflow</div></div>
            <div className="h-72">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart data={monthly}>
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis dataKey="month" />
                  <YAxis />
                  <Tooltip formatter={(v)=>fmt(Number(v))} />
                  <Legend />
                  <Bar dataKey="income" name="Income" fill="#16a34a" />
                  <Bar dataKey="outflow" name="Outflow" fill="#ef4444" />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </CardContent>
        </Card>
        )}

{/* Category pie */}
        {section === 'reports' && (
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="flex items-center gap-2 mb-4"><FileSpreadsheet size={18}/><div className="font-medium">Spending by Category (all months)</div></div>
            <div className="h-72">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={dynamicCategoryOrder.map(c=>({ name:c, value: categoryTotals[c]||0 }))}
                       dataKey="value" nameKey="name" outerRadius={110}>
                    {dynamicCategoryOrder.map((c,i)=> (
                      <Cell key={i} fill={CATEGORY_COLORS[c] || colors[i % colors.length]} />
                    ))}
                  </Pie>
                  <Tooltip formatter={(v)=>fmt(Number(v))} />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>
          </CardContent>
        </Card>
        )}

{/* Cash Flow Sankey */}
        {section === 'reports' && (
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="flex items-center justify-between gap-4 mb-4">
              <div className="flex items-center gap-2"><TrendingUp size={18} /><div className="font-medium">Cash Flow</div></div>
              <div className="flex items-center gap-2 text-sm">
                <Label className="text-slate-600">From</Label>
                <Input type="month" value={sankeyStartMonth} onChange={(e)=> setSankeyStartMonth(e.target.value)} />
                <Label className="text-slate-600">To</Label>
                <Input type="month" value={sankeyEndMonth} onChange={(e)=> setSankeyEndMonth(e.target.value)} />
                <Button variant="outline" onClick={()=>{ setSankeyStartMonth(""); setSankeyEndMonth(""); }}>Reset</Button>
                <Button variant="outline" onClick={()=> setAccountFilterOpen(v=>!v)}>{accountFilterOpen ? 'Hide' : 'Filter'} Accounts</Button>
                <div className="ml-2 inline-flex rounded-md border">
                  <button className={`px-3 py-1 text-sm ${cashFlowTab==='three' ? 'bg-slate-200' : ''}`} onClick={()=> setCashFlowTab('three')}>Three‑Tier Sankey</button>
                  <button className={`px-3 py-1 text-sm ${cashFlowTab==='combo' ? 'bg-slate-200' : ''}`} onClick={()=> setCashFlowTab('combo')}>Transfers + External</button>
                </div>
              </div>
            </div>
            {accountFilterOpen && (
              <div className="mb-3 flex flex-wrap gap-3 text-sm">
                {Array.from(new Set(enriched.map(t => t.source || 'Unlabeled'))).map(acc => (
                  <label key={acc} className="inline-flex items-center gap-2 border rounded px-2 py-1">
                    <input
                      type="checkbox"
                      checked={selectedAccounts.length===0 ? true : selectedAccounts.includes(acc)}
                      onChange={(e)=> {
                        setSelectedAccounts(prev => {
                          if (e.target.checked){
                            if (prev.length===0) return [acc];
                            return Array.from(new Set([...prev, acc]));
                          } else {
                            if (prev.length===0){
                              const all = Array.from(new Set(enriched.map(t => t.source || 'Unlabeled')));
                              return all.filter(a => a !== acc);
                            }
                            return prev.filter(a => a !== acc);
                          }
                        })
                      }}
                    />
                    {acc}
                  </label>
                ))}
                {selectedAccounts.length>0 && (
                  <Button variant="outline" onClick={()=> setSelectedAccounts([])}>Clear</Button>
                )}
              </div>
            )}
            {cashFlowTab === 'three' ? (
              <>
                <div className="h-96">
                  <ResponsiveContainer width="100%" height="100%">
                    <Sankey
                      data={sankeyData as any}
                      nodePadding={18}
                      nodeWidth={18}
                      margin={{ left: 20, right: 20, top: 10, bottom: 10 }}
                      node={<CustomSankeyNode />}
                      link={<CustomSankeyLink />}
                    >
                      <Tooltip formatter={(v:any)=> (typeof v === 'number' ? fmt(v) : v)} />
                    </Sankey>
                  </ResponsiveContainer>
                </div>
                <div className="mt-2 text-xs text-slate-500">Income → Accounts → Expenses; blue links show net transfers between accounts.</div>
              </>
            ) : (
              <>
                <div className="grid md:grid-cols-2 gap-4">
                  <div className="h-96 border rounded-md p-2">
                    <div className="text-sm font-medium mb-1">Transfers Chord (accounts)</div>
                    <div className="h-[calc(100%-1.5rem)]"><TransfersChord /></div>
                  </div>
                  <div className="space-y-4">
                    <div className="h-44 border rounded-md p-2">
                      <div className="text-sm font-medium mb-1">Income → Accounts</div>
                      <ResponsiveContainer width="100%" height="80%">
                        <Sankey
                          data={(function(){
                            const nodes: Array<{name:string,color?:string}> = [];
                            const idx: Record<string, number> = {};
                            const id = (type:'inc'|'acc', name:string)=>`${type}:${name}`;
                            const add=(type:'inc'|'acc', name:string, color?:string)=>{ const key=id(type,name); if(idx[key]!==undefined) return idx[key]; const i=nodes.length; nodes.push({name,color}); idx[key]=i; return i; };
                            flowSlices.incomeCats.forEach(c=> add('inc', c, CATEGORY_COLORS[c]||'#16a34a'));
                            flowSlices.accounts.forEach(a=> add('acc', a, '#94a3b8'));
                            const links = flowSlices.incomeLinks.map(l=>({ source: idx[id('inc', l.from)], target: idx[id('acc', l.to)], value: l.value, color: CATEGORY_COLORS[l.from]||'#16a34a' }));
                            return { nodes, links } as any;
                          })()}
                          nodeWidth={14}
                          nodePadding={14}
                          margin={{left:10,right:10,top:10,bottom:10}}
                          node={<CustomSankeyNode />}
                          link={<CustomSankeyLink />}
                        >
                          <Tooltip formatter={(v:any)=> (typeof v==='number'? fmt(v): v)} />
                        </Sankey>
                      </ResponsiveContainer>
                    </div>
                    <div className="h-44 border rounded-md p-2">
                      <div className="text-sm font-medium mb-1">Accounts → Expenses</div>
                      <ResponsiveContainer width="100%" height="80%">
                        <Sankey
                          data={(function(){
                            const nodes: Array<{name:string,color?:string}> = [];
                            const idx: Record<string, number> = {};
                            const id = (type:'acc'|'exp', name:string)=>`${type}:${name}`;
                            const add=(type:'acc'|'exp', name:string, color?:string)=>{ const key=id(type,name); if(idx[key]!==undefined) return idx[key]; const i=nodes.length; nodes.push({name,color}); idx[key]=i; return i; };
                            flowSlices.accounts.forEach(a=> add('acc', a, '#94a3b8'));
                            flowSlices.expenseCats.forEach(c=> add('exp', c, CATEGORY_COLORS[c]||'#ef4444'));
                            const links = flowSlices.outLinks.map(l=>({ source: idx[id('acc', l.from)], target: idx[id('exp', l.to)], value: l.value, color: CATEGORY_COLORS[l.to]||'#ef4444' }));
                            return { nodes, links } as any;
                          })()}
                          nodeWidth={14}
                          nodePadding={14}
                          margin={{left:10,right:10,top:10,bottom:10}}
                          node={<CustomSankeyNode />}
                          link={<CustomSankeyLink />}
                        >
                          <Tooltip formatter={(v:any)=> (typeof v==='number'? fmt(v): v)} />
                        </Sankey>
                      </ResponsiveContainer>
                    </div>
                  </div>
                </div>
                <div className="mt-2 text-xs text-slate-500">Left: internal transfers between accounts. Right: external flows in/out.</div>
              </>
            )}
          </CardContent>
        </Card>
        )}

        {currentPendingSignCheck && (
          <div className="fixed inset-0 z-50 grid place-items-center bg-black/40 p-4" role="dialog" aria-modal="true">
            <div className="w-[min(90vw,520px)] max-w-xl rounded-md bg-white shadow-lg">
              <div className="flex items-center justify-between border-b px-4 py-3">
                <div className="font-medium">Confirm Sign Convention</div>
                <button className="rounded p-1 text-slate-600 hover:bg-slate-100" aria-label="Close" onClick={()=> handleSignDecision(false)}>
                  <X size={16} />
                </button>
              </div>
              <div className="space-y-3 px-4 py-4 text-sm text-slate-700">
                <p>
                  The file <strong>{currentPendingSignCheck.fileName}</strong> appears to record expenses as positive values.
                </p>
                <p>
                  Flip the sign of all transactions from this file so expenses become negative (standard convention)?
                </p>
              </div>
              <div className="flex items-center justify-end gap-2 border-t px-4 py-3">
                <Button variant="outline" onClick={()=> handleSignDecision(false)}>Keep as-is</Button>
                <Button onClick={()=> handleSignDecision(true)}>Flip amounts</Button>
              </div>
            </div>
          </div>
        )}

        {/* Drilldown Modal */}
        {drill && (
          <div className="fixed inset-0 z-50 grid place-items-center bg-black/30 p-4" role="dialog" aria-modal="true">
            <div className="w-[min(90vw,720px)] max-h-[80vh] overflow-auto rounded-md bg-white text-slate-900 shadow-lg">
              <div className="flex items-center justify-between border-b px-4 py-3">
                <div className="font-medium">{drill.title}</div>
                <button className="rounded p-1 text-slate-600 hover:bg-slate-100" aria-label="Close" onClick={()=> setDrill(null)}>
                  <X size={16} />
                </button>
              </div>
              <div className="p-4">
                <table className="w-full text-sm">
                  <thead className="text-slate-500">
                    <tr>
                      <th className="text-left py-2 pr-3">Counterparty</th>
                      <th className="text-right py-2">Amount</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y">
                    {drill.rows.map((r,i)=>(
                      <tr key={i}>
                        <td className="py-2 pr-3">{r.label}</td>
                        <td className="py-2 text-right">{fmt(r.amount)}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* Loan inputs */}
        {section === 'loans' && (
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6 space-y-4">
            <div className="flex items-center gap-2"><Calculator size={18}/><div className="font-medium">Loan & Assumptions</div></div>
            <div className="grid md:grid-cols-3 gap-4">
              <div>
                <Label>Home Price</Label>
                <Input type="number" value={price} onChange={e=>setPrice(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Down Payment (%)</Label>
                <Input type="number" value={downPct} onChange={e=>setDownPct(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Rate (APR %)</Label>
                <Input type="number" value={rate} onChange={e=>setRate(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Term (years)</Label>
                <Input type="number" value={term} onChange={e=>setTerm(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Taxes + Insurance (monthly)</Label>
                <Input type="number" value={taxIns} onChange={e=>setTaxIns(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>HOA (monthly)</Label>
                <Input type="number" value={hoa} onChange={e=>setHoa(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>HOA Growth (%/yr)</Label>
                <Input type="number" value={hoaGrowth} onChange={e=>setHoaGrowth(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>PMI (enabled)</Label>
                <div className="flex items-center gap-2 mt-2">
                  <input id="pmiOn" type="checkbox" checked={pmiOn} onChange={()=>setPmiOn(v=>!v)} />
                  <Label htmlFor="pmiOn">Include PMI</Label>
                </div>
              </div>
              <div>
                <Label>PMI (monthly)</Label>
                <Input type="number" value={pmiMonthly} onChange={e=>setPmiMonthly(Number(e.target.value)||0)} />
              </div>
            </div>

            <div className="grid md:grid-cols-4 gap-4 text-sm">
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">Loan Amount</div>
                <div className="text-lg font-semibold">{fmt(loanAmt)}</div>
              </div>
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">P&I (monthly)</div>
                <div className="text-lg font-semibold">{fmt(mortgagePayment(loanAmt, rate/100, term))}</div>
              </div>
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">PITI + PMI</div>
                <div className="text-lg font-semibold">{fmt(piti)}</div>
              </div>
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">Total Mo. Housing (Yr1)</div>
                <div className="text-lg font-semibold">{fmt(piti + hoa)}</div>
              </div>
            </div>
          </CardContent>
        </Card>
        )}

        {/* Income growth + projection */}
        {(section === 'reports' || section === 'loans') && (
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6 space-y-4">
            <div className="flex items-center gap-2"><DollarSign size={18}/><div className="font-medium">Income Growth & 10-Year Cash Flow</div></div>
            <div className="grid md:grid-cols-3 gap-4">
              <div>
                <Label>Income Growth (%/yr)</Label>
                <Input type="number" value={incomeGrowth} onChange={e=>setIncomeGrowth(Number(e.target.value)||0)} />
                <div className="text-xs text-slate-500 mt-1">Applied to your average net inflows inferred from uploads.</div>
              </div>
              <div>
                <Label>Avg Net Inflows (detected)</Label>
                <div className="mt-2 text-lg">{fmt(avgNetIncome || 0)}</div>
              </div>
              <div>
                <Label>Avg Discretionary (detected)</Label>
                <div className="mt-2 text-lg">{fmt(avgDiscretionary || 0)}</div>
              </div>
            </div>

            <div className="h-80">
              <ResponsiveContainer width="100%" height="100%">
                <LineChart data={projection}>
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis dataKey="Year" />
                  <YAxis />
                  <Tooltip formatter={(v:any)=> typeof v === 'number' ? fmt(v): v} />
                  <Legend />
                  <Line type="monotone" dataKey="Est_Monthly_Net_Income" name="Net Income (mo)" stroke="#16a34a" />
                  <Line type="monotone" dataKey="Monthly_Housing" name="Housing (mo)" stroke="#f59e0b" />
                  <Line type="monotone" dataKey="Monthly_Cash_Flow" name="Cash Flow (mo)" stroke="#2563eb" />
                </LineChart>
              </ResponsiveContainer>
            </div>

            <div className="text-sm text-slate-600">Tip: Reduce discretionary spend by setting a monthly cap. The model already assumes a modest ~$300/month reduction compared to your detected average to illustrate a realistic, sustainable path.</div>
          </CardContent>
        </Card>
        )}

        {/* Net Worth */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6 space-y-4">
            <div className="flex items-center gap-2"><DollarSign size={18}/><div className="font-medium">Net Worth</div></div>
            <div className="grid md:grid-cols-5 gap-4">
              <div>
                <Label>Cash & Banks</Label>
                <Input type="number" value={nwCash} onChange={e=> setNwCash(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Investments</Label>
                <Input type="number" value={nwInvest} onChange={e=> setNwInvest(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Other Assets</Label>
                <Input type="number" value={nwOtherAssets} onChange={e=> setNwOtherAssets(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Debts</Label>
                <Input type="number" value={nwDebt} onChange={e=> setNwDebt(Number(e.target.value)||0)} />
              </div>
              <div>
                <Label>Other Liabilities</Label>
                <Input type="number" value={nwOtherDebt} onChange={e=> setNwOtherDebt(Number(e.target.value)||0)} />
              </div>
            </div>
            <div className="grid md:grid-cols-3 gap-4">
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">Assets</div>
                <div className="text-lg font-semibold">{fmt(nwCash + nwInvest + nwOtherAssets)}</div>
              </div>
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">Liabilities</div>
                <div className="text-lg font-semibold">{fmt(nwDebt + nwOtherDebt)}</div>
              </div>
              <div className="p-3 rounded-xl bg-white border">
                <div className="text-slate-500">Net Worth</div>
                <div className={`text-lg font-semibold ${((nwCash + nwInvest + nwOtherAssets) - (nwDebt + nwOtherDebt)) >= 0 ? 'text-emerald-600' : 'text-red-600'}`}>
                  {fmt((nwCash + nwInvest + nwOtherAssets) - (nwDebt + nwOtherDebt))}
                </div>
              </div>
            </div>
          </CardContent>
        </Card>

        {/* Notes */}
        <div className="text-xs text-slate-500 leading-relaxed">
          <p className="mb-2">Notes & Assumptions: Positive amounts are treated as inflows (income); negatives as outflows. If your CSV uses the opposite convention, toggle 
            <span className="inline-block mx-1 px-1 rounded bg-slate-200">positive = outflow</span> to flip signs. Categorization is heuristic—edit the keyword map in code to tailor for your banks/merchants.
          </p>
          <p>Affordability thresholds are personal and lender-specific (front-end DTI 28–31%, back-end 36–43% typical). This tool focuses on cash flow realism using your actual transactions.</p>
        </div>
      </div>
    </div>
  );
}
