import React, { useMemo, useState } from "react";
import { Card, CardContent } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Upload, Calculator, FileSpreadsheet, TrendingUp, DollarSign } from "lucide-react";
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
}

// -----------------------------
// Categorization heuristics
// -----------------------------
const CATEGORY_KEYWORDS: Record<string, string[]> = {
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
  "Income",
  "Transfers",
  "Other",
];

function categorize(desc: string, amount:number): string {
  const up = (desc||"").toUpperCase();
  if (amount > 0) return "Income"; // default inflow considered income unless caught as transfer
  // Map outflows by keywords
  for (const [cat, keys] of Object.entries(CATEGORY_KEYWORDS)) {
    if (keys.some(k => up.includes(k))) return cat;
  }
  // Transfers & payments
  if (/PAYMENT|TRANSFER|PAY YOURSELF|PAYRANGE|ZELLE|VENMO|PAYMENT THANK YOU/i.test(up)) return "Transfers";
  return "Other";
}

// Robust CSV/XLSX sniffers
function normalizeRecords(rows:any[]): Txn[] {
  // Try common column names
  const guess = (obj:any, keys:string[]) => keys.find(k => Object.keys(obj).some(ok => ok.toLowerCase().includes(k.toLowerCase())));
  const txns: Txn[] = [];
  for (const r of rows) {
    if (!r) continue;
    const dateKey = guess(r, ["date", "transaction date", "posted", "post date"]);
    const descKey = guess(r, ["description", "merchant", "name", "details"]);
    const amtKey = guess(r, ["amount", "amt", "value", "debit", "credit"]);
    if (!dateKey || !descKey || !amtKey) continue;

    const rawAmt = parseFloat((r[amtKey] ?? "").toString().replace(/[^0-9\-\.]/g, ""));
    if (isNaN(rawAmt)) continue;

    // Heuristic: many CSVs use positive for outflow. Let user flip later; default assume negative=outflow
    const amount = rawAmt;

    // Parse date
    const d = new Date(r[dateKey]);
    const date = isNaN(d.getTime()) ? new Date(String(r[dateKey]).replace(/(\d{2})\/(\d{2})\/(\d{2,4})/, "$3-$1-$2")) : d;

    txns.push({
      date,
      description: String(r[descKey] ?? "").trim(),
      amount,
      raw: r,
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
export default function LoanModel(){
  const [rows, setRows] = useState<Txn[]>([]);
  const [flipSign, setFlipSign] = useState(false); // if your CSV uses positive=outflow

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

  function parseFile(f:File){
    const ext = f.name.split('.').pop()?.toLowerCase();
    if (ext === 'csv'){
      Papa.parse(f, {
        header:true,
        skipEmptyLines:true,
        complete: (res) => {
          const tx = normalizeRecords(res.data as any[]);
          setRows(curr => [...curr, ...tx]);
        }
      });
    } else if (ext && ["xls", "xlsx"].includes(ext)){
      const reader = new FileReader();
      reader.onload = e => {
        const wb = XLSX.read(e.target?.result, {type:'binary'});
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const json = XLSX.utils.sheet_to_json(sheet, {defval: ""});
        const tx = normalizeRecords(json as any[]);
        setRows(curr => [...curr, ...tx]);
      };
      reader.readAsBinaryString(f);
    } else {
      alert("Please upload a CSV or Excel file (.csv/.xls/.xlsx)");
    }
  }

  const txns = useMemo(() => rows.map(t => ({
    ...t,
    amount: flipSign ? -t.amount : t.amount
  })), [rows, flipSign]);

  // Categorize & rollup
  const enriched = useMemo(() => txns.map(t => ({...t, category: categorize(t.description, t.amount)})), [txns]);

  const monthly = useMemo(() => {
    const by: Record<string, {income:number, outflow:number, categories: Record<string, number>}> = {};
    for (const t of enriched){
      const k = monthKey(t.date);
      by[k] ||= {income:0, outflow:0, categories:{}};
      if (t.amount > 0){
        by[k].income += t.amount;
      } else {
        const amt = Math.abs(t.amount);
        by[k].outflow += amt;
        const cat = t.category;
        by[k].categories[cat] = (by[k].categories[cat]||0) + amt;
      }
    }
    return Object.entries(by).sort((a,b)=>a[0]<b[0]? -1: 1).map(([k,v])=>({month:k, ...v}));
  }, [enriched]);

  const categoryTotals = useMemo(() => {
    const acc: Record<string, number> = {};
    for (const t of enriched){
      if (t.amount < 0){
        const key = t.category;
        acc[key] = (acc[key]||0) + Math.abs(t.amount);
      }
    }
    return acc;
  }, [enriched]);

  // Income estimate (net) = average of positive inflows per month
  const avgNetIncome = useMemo(() => {
    if (!monthly.length) return 0;
    const avg = monthly.reduce((s,m)=> s + m.income, 0) / monthly.length;
    return avg || 0;
  }, [monthly]);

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

  const colors = ["#2563eb", "#10b981", "#f59e0b", "#ef4444", "#8b5cf6", "#14b8a6", "#f97316", "#64748b", "#22c55e"]; // will be overridden by recharts default if not used

  return (
    <div className="min-h-screen p-4 md:p-8 bg-slate-50">
      <div className="max-w-6xl mx-auto grid gap-6">
        <header className="flex items-center justify-between">
          <h1 className="text-2xl md:text-3xl font-semibold">Affordability Analyzer</h1>
          <div className="text-sm text-slate-500">Upload transactions → categorize → model loan affordability</div>
        </header>

        {/* Upload */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="grid md:grid-cols-3 gap-4 items-end">
              <div className="md:col-span-2">
                <Label className="mb-2 block">Upload CSV / Excel (you can add multiple files)</Label>
                <Input type="file" accept=".csv, .xls, .xlsx" onChange={(e)=>{
                  const f = e.target.files?.[0];
                  if (f) parseFile(f);
                }} />
                <div className="mt-2 text-xs text-slate-500 flex items-center gap-2"><Upload size={14}/> For PDFs, convert to CSV/Excel first.</div>
              </div>
              <div className="flex items-center gap-3">
                <input id="flip" type="checkbox" className="h-4 w-4" checked={flipSign} onChange={()=>setFlipSign(v=>!v)} />
                <Label htmlFor="flip">My CSV uses positive = outflow</Label>
              </div>
            </div>
          </CardContent>
        </Card>

        {/* Summary */}
        <div className="grid md:grid-cols-3 gap-4">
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
              <div className="text-slate-600 text-sm">Avg Monthly Discretionary (Dining/Shopping/Travel/Entertainment)</div>
              <div className="text-2xl font-semibold">{fmt(avgDiscretionary)}</div>
            </CardContent>
          </Card>
        </div>

        {/* Monthly income vs outflow */}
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
                  <Bar dataKey="income" name="Income" />
                  <Bar dataKey="outflow" name="Outflow" />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </CardContent>
        </Card>

        {/* Category pie */}
        <Card className="shadow-sm">
          <CardContent className="p-4 md:p-6">
            <div className="flex items-center gap-2 mb-4"><FileSpreadsheet size={18}/><div className="font-medium">Spending by Category (all months)</div></div>
            <div className="h-72">
              <ResponsiveContainer width="100%" height="100%">
                <PieChart>
                  <Pie data={CATEGORY_ORDER.map(c=>({ name:c, value: categoryTotals[c]||0 }))}
                       dataKey="value" nameKey="name" outerRadius={110}>
                    {CATEGORY_ORDER.map((_,i)=> <Cell key={i} />)}
                  </Pie>
                  <Tooltip formatter={(v)=>fmt(Number(v))} />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>
          </CardContent>
        </Card>

        {/* Loan inputs */}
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

        {/* Income growth + projection */}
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
                  <Line type="monotone" dataKey="Est_Monthly_Net_Income" name="Net Income (mo)" />
                  <Line type="monotone" dataKey="Monthly_Housing" name="Housing (mo)" />
                  <Line type="monotone" dataKey="Monthly_Cash_Flow" name="Cash Flow (mo)" />
                </LineChart>
              </ResponsiveContainer>
            </div>

            <div className="text-sm text-slate-600">Tip: Reduce discretionary spend by setting a monthly cap. The model already assumes a modest ~$300/month reduction compared to your detected average to illustrate a realistic, sustainable path.</div>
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
