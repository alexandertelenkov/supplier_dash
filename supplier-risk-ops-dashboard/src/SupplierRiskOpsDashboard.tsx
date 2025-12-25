import React, { useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import { motion } from "framer-motion";
import {
  AlertCircle,
  BarChart3,
  CalendarDays,
  CheckCircle2,
  ClipboardList,
  Database,
  Download,
  FileUp,
  RefreshCw,
  Search,
  Settings,
  ShieldAlert,
  Split,
  Tag,
  Trash2,
  Upload,
  Users,
} from "lucide-react";

// UI (lightweight shadcn-compatible API)
import { Card, CardContent, CardHeader, CardTitle } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Badge } from "@/components/ui/badge";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import { Textarea } from "@/components/ui/textarea";
import { Separator } from "@/components/ui/separator";
import { Dialog, DialogContent, DialogHeader, DialogTitle, DialogTrigger } from "@/components/ui/dialog";
import {
  Table,
  TableBody,
  TableCell,
  TableHead,
  TableHeader,
  TableRow,
} from "@/components/ui/table";
import {
  BarChart,
  Bar,
  XAxis,
  YAxis,
  Tooltip,
  ResponsiveContainer,
  CartesianGrid,
  Legend,
} from "recharts";

/**
 * Supplier Risk Ops Dashboard
 *
 * End-to-end:
 * - Import XLSX -> normalize -> build Supplier Master (1 supplier code = 1 canonical name)
 * - Dashboard KPIs, funnel, category & country analytics, click-to-drilldown
 * - Supplier Workbench: filters, quick actions, status tracking
 * - Bulk updates: risk/non-risk, contract status, canonical name
 * - Duplicate detection (same code, different names) + recommended canonical
 * - Governance: Settings layer (supplier overrides + category/family rules)
 * - Activity Log of every action (import, edits, bulk updates, decisions)
 * - Notes / action calendar (who / date / what done / what next)
 * - Local persistence (localStorage) + Export/Import JSON snapshot
 */

// -----------------------------
// Types
// -----------------------------

type RiskLevel = "High" | "Non-risk" | "Unknown";
type ContractStatus = "Not sent" | "Sent" | "Signed" | "Review" | "Not compliant" | "N/A";

type FactRow = {
  supplierName?: string;
  supplierCode?: string;
  country?: string;
  entity?: string;
  year?: string | number;
  category?: string; // Europe Catman category
  family?: string; // FAMILY NAME
  subFamily?: string; // SUB-FAMILY NAME
  spend?: number;
  po?: number;
  riskFlag?: string; // Yes/No/#REF!/blank
  status?: string; // Agreement signed/sent/Asessed/etc
  completion?: string; // Completion status
};

type SupplierOverride = {
  canonicalName?: string;
  risk?: RiskLevel;
  contractStatus?: ContractStatus;
  note?: string;
};

type CategoryRule = {
  key: string; // category or family name
  scope: "Category" | "Family";
  defaultRisk: RiskLevel; // policy layer
  comment?: string;
};

type SupplierMaster = {
  code: string;
  canonicalName: string;
  nameCandidates: { name: string; count: number }[];
  countries: string[];
  categories: string[];
  families: string[];
  subFamilies: string[];
  totalSpend: number;
  totalPO: number;
  risk: RiskLevel;
  evaluated: boolean;
  contractNeeded: boolean;
  contractStatus: ContractStatus;
  lastTouch?: string; // from activity log
};

type LogEntry = {
  id: string;
  ts: string; // ISO
  actor: string;
  type:
    | "IMPORT"
    | "BULK_UPDATE"
    | "SUPPLIER_OVERRIDE"
    | "CANONICAL_DECISION"
    | "STATUS_UPDATE"
    | "CATEGORY_RULE"
    | "TASK"
    | "RESET";
  summary: string;
  details?: any;
};

type Task = {
  id: string;
  date: string; // YYYY-MM-DD
  owner: string;
  title: string;
  note?: string;
  supplierCode?: string;
  status: "todo" | "done";
};

// -----------------------------
// Local persistence
// -----------------------------

const LS_KEY = "supplier-risk-ops-dashboard:v1";

type PersistedDB = {
  factRows: FactRow[];
  overrides: Record<string, SupplierOverride>; // by supplier code
  categoryRules: CategoryRule[];
  tasks: Task[];
  log: LogEntry[];
};

function nowIso() {
  return new Date().toISOString();
}

function uuid() {
  return Math.random().toString(16).slice(2) + "-" + Math.random().toString(16).slice(2);
}

function safeStr(v: any) {
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

function normCode(v: any) {
  // preserve leading zeros by treating as string
  const s = safeStr(v);
  return s;
}

function toNum(v: any): number {
  if (v === null || v === undefined || v === "") return 0;
  const n = Number(v);
  return Number.isFinite(n) ? n : 0;
}

function uniq<T>(arr: T[]) {
  return Array.from(new Set(arr)).filter((x) => x !== undefined && x !== null) as T[];
}

function pickCanonicalByFrequency(candidates: { name: string; count: number }[]) {
  if (!candidates.length) return "";
  const sorted = [...candidates].sort((a, b) => b.count - a.count);
  return sorted[0].name;
}


function normalizeContractStatus(raw: string): ContractStatus {
  const s = safeStr(raw).toLowerCase();
  if (!s) return "Not sent";
  if (s.includes("not compliant")) return "Not compliant";
  if (s.includes("signed")) return "Signed";
  if (s.includes("sent")) return "Sent";
  if (s.includes("review")) return "Review";
  // common typos in tracker
  if (s.includes("assess") || s.includes("asess") || s.includes("asessed") || s.includes("assessed")) return "Not sent";
  return "Not sent";
}

function riskFromFlags(flags: (string | null | undefined)[]): RiskLevel {
  const normalized = flags
    .map((x) => safeStr(x))
    .filter(Boolean)
    .map((x) => x.toUpperCase());

  // Any explicit YES -> High
  if (normalized.some((x) => x === "YES")) return "High";

  // #REF! / blanks -> Unknown
  if (normalized.some((x) => x.includes("#REF")) || normalized.length === 0) return "Unknown";

  // All NO -> Non-risk
  if (normalized.every((x) => x === "NO")) return "Non-risk";

  return "Unknown";
}

function evaluatedFromFlags(flags: (string | null | undefined)[]) {
  const normalized = flags
    .map((x) => safeStr(x))
    .filter(Boolean)
    .map((x) => x.toUpperCase());
  if (normalized.length === 0) return false;
  if (normalized.some((x) => x.includes("#REF"))) return false;
  // Evaluated means: only YES/NO present
  return normalized.every((x) => x === "YES" || x === "NO");
}

function loadDB(): PersistedDB {
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (!raw) {
      return { factRows: [], overrides: {}, categoryRules: [], tasks: [], log: [] };
    }
    const parsed = JSON.parse(raw);
    return {
      factRows: Array.isArray(parsed.factRows) ? parsed.factRows : [],
      overrides: parsed.overrides ?? {},
      categoryRules: Array.isArray(parsed.categoryRules) ? parsed.categoryRules : [],
      tasks: Array.isArray(parsed.tasks) ? parsed.tasks : [],
      log: Array.isArray(parsed.log) ? parsed.log : [],
    };
  } catch {
    return { factRows: [], overrides: {}, categoryRules: [], tasks: [], log: [] };
  }
}

function saveDB(db: PersistedDB) {
  localStorage.setItem(LS_KEY, JSON.stringify(db));
}

// -----------------------------
// XLSX import helpers (robust to "header starts at row X")
// -----------------------------

type SheetMatrix = any[][];

function sheetToMatrix(ws: XLSX.WorkSheet): SheetMatrix {
  return XLSX.utils.sheet_to_json(ws, { header: 1, defval: null }) as any[][];
}

function findHeaderRowIndex(matrix: SheetMatrix, requiredHeaders: string[], maxScan = 60): number {
  const req = requiredHeaders.map((h) => h.toLowerCase());
  for (let i = 0; i < Math.min(matrix.length, maxScan); i++) {
    const row = matrix[i] ?? [];
    const rowLower = row.map((c) => safeStr(c).toLowerCase());
    const hits = req.filter((h) => rowLower.includes(h)).length;
    if (hits >= Math.max(2, Math.ceil(req.length * 0.5))) {
      return i;
    }
  }
  return 0;
}

function buildHeaderMap(headerRow: any[]): Record<string, number> {
  const map: Record<string, number> = {};
  headerRow.forEach((cell, idx) => {
    const key = safeStr(cell);
    if (!key) return;
    map[key.toLowerCase()] = idx;
  });
  return map;
}

const HEADER_ALIASES: Record<keyof FactRow, string[]> = {
  // In your tracker the "Grouping Supplier" column is the cleanest name to use for canonical selection.
  supplierName: ["grouping supplier", "grouping_supplier", "supplier_name", "supplier name", "name", "supplier"],
  supplierCode: ["supplier_code_erp", "supplier_code", "supplier code", "supplier nr", "suppliercode"],
  country: ["country"],
  entity: ["entity"],
  year: ["year"],
  category: ["europe catman category", "europe catman category risk list"],
  family: ["family name", "family name.1", "family", "family name (raw)"],
  subFamily: ["sub-family name", "sub family name", "sub-family", "sub_family name", "sub-family name.1"],
  spend: ["spend", "sum spent", "sum_spend"],
  po: ["# po", "po", "po count", "po_number"],
  // Tracker variants: Risk / RIsk / Risk Evolution
  riskFlag: ["risk", "risk by given data", "riskflag", "risk (final)", "risk evolution", "risk status", "risk.1", "rIsk".toLowerCase()],
  status: ["status", "agreement status", "contract status"],
  completion: ["completion status", "completion", "evaluation completion"],
};

function getCellByAliases(row: any[], headerMap: Record<string, number>, aliases: string[]) {
  for (const a of aliases) {
    const idx = headerMap[a.toLowerCase()];
    if (idx !== undefined) return row[idx];
  }
  return null;
}

function parseFactSheet(ws: XLSX.WorkSheet, requiredForHeaderDetection: string[]): FactRow[] {
  const matrix = sheetToMatrix(ws);
  const headerIdx = findHeaderRowIndex(matrix, requiredForHeaderDetection);
  const headerRow = matrix[headerIdx] ?? [];
  const headerMap = buildHeaderMap(headerRow);
  const rows = matrix.slice(headerIdx + 1);

  const out: FactRow[] = [];
  for (const r of rows) {
    if (!r || r.every((c) => safeStr(c) === "")) continue;

    const supplierCode = normCode(getCellByAliases(r, headerMap, HEADER_ALIASES.supplierCode));
    const supplierName = safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.supplierName));
    if (!supplierCode && !supplierName) continue;

    out.push({
      supplierName,
      supplierCode,
      country: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.country)),
      entity: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.entity)),
      year: getCellByAliases(r, headerMap, HEADER_ALIASES.year) ?? "",
      category: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.category)),
      family: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.family)),
      subFamily: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.subFamily)),
      spend: toNum(getCellByAliases(r, headerMap, HEADER_ALIASES.spend)),
      po: toNum(getCellByAliases(r, headerMap, HEADER_ALIASES.po)),
      riskFlag: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.riskFlag)),
      status: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.status)),
      completion: safeStr(getCellByAliases(r, headerMap, HEADER_ALIASES.completion)),
    });
  }

  return out;
}

// Specialized parser: Risk Evaluation Overview has TWO risk columns ("Risk" and "RIsk").
// We explicitly prefer the final one ("RIsk"), because the "Risk" column often contains "Evaluating".
function parseRiskEvalOverview(ws: XLSX.WorkSheet): FactRow[] {
  const matrix = sheetToMatrix(ws);
  const headerIdx = findHeaderRowIndex(matrix, ["Supplier Name", "Supplier Code", "RIsk", "Europe Catman category", "FAMILY NAME", "Spend", "# PO"]);
  const headerRow = matrix[headerIdx] ?? [];
  const headerMap = buildHeaderMap(headerRow);
  const rows = matrix.slice(headerIdx + 1);

  const getCell = (row: any[], header: string) => {
    const idx = headerMap[header.toLowerCase()];
    return idx === undefined ? null : row[idx];
  };

  const out: FactRow[] = [];
  for (const r of rows) {
    if (!r || r.every((c) => safeStr(c) === "")) continue;

    const supplierCode = normCode(
      getCell(r, "Supplier Code") ??
        getCell(r, "Supplier nr") ??
        getCell(r, "supplier_code_erp") ??
        getCell(r, "supplier_code")
    );
    const supplierName = safeStr(getCell(r, "Supplier Name") ?? getCell(r, "supplier_name") ?? getCell(r, "Name"));
    if (!supplierCode && !supplierName) continue;

    const finalRisk = safeStr(getCell(r, "RIsk")) || safeStr(getCell(r, "Risk"));

    out.push({
      supplierName,
      supplierCode,
      category: safeStr(getCell(r, "Europe Catman category")),
      family: safeStr(getCell(r, "FAMILY NAME")),
      subFamily: safeStr(getCell(r, "SUB-FAMILY NAME")),
      country: safeStr(getCell(r, "Country")),
      entity: safeStr(getCell(r, "Entity")),
      spend: toNum(getCell(r, "Spend")),
      po: toNum(getCell(r, "# PO")),
      riskFlag: finalRisk,
      completion: safeStr(getCell(r, "Completion status")),
      status: safeStr(getCell(r, "Status")),
    });
  }

  return out;
}


// -----------------------------
// Import helpers for non-snapshot JSON + Settings rules
// -----------------------------

function mergeCategoryRules(existing: CategoryRule[], incoming: CategoryRule[]) {
  if (!incoming.length) return existing;
  const seen = new Set(existing.map((r) => `${r.scope}:${safeStr(r.key).toLowerCase()}`));
  const merged = [...existing];
  for (const r of incoming) {
    const k = `${r.scope}:${safeStr(r.key).toLowerCase()}`;
    if (seen.has(k)) continue;
    seen.add(k);
    merged.push(r);
  }
  return merged;
}

function parseFamilyRiskRulesFromSettings(ws: XLSX.WorkSheet): CategoryRule[] {
  // Settings contains a "Table 2" with columns: FAMILY NAME.1 + Risk (Yes/No/#REF!)
  const matrix = sheetToMatrix(ws);
  const headerIdx = findHeaderRowIndex(matrix, ["family name", "risk"]);
  const headerRow = matrix[headerIdx] ?? [];
  const headerMap = buildHeaderMap(headerRow);

  const famIdx =
    headerMap["family name.1"] ??
    headerMap["family name"] ??
    headerMap["family"] ??
    null;

  const riskIdx = headerMap["risk"] ?? null;

  if (famIdx === null || riskIdx === null) return [];

  const buckets: Record<string, Set<RiskLevel>> = {};
  const rows = matrix.slice(headerIdx + 1);
  for (const r of rows) {
    if (!r) continue;
    const fam = safeStr(r[famIdx]);
    const rawRisk = safeStr(r[riskIdx]);
    if (!fam || !rawRisk) continue;

    let rl: RiskLevel = "Unknown";
    const yn = normYesNo(rawRisk);
    if (yn === "Yes") rl = "High";
    else if (yn === "No") rl = "Non-risk";
    else if (rawRisk.toUpperCase().includes("#REF")) rl = "Unknown";
    else continue; // ignore unrecognized values

    buckets[fam] = buckets[fam] || new Set<RiskLevel>();
    buckets[fam].add(rl);
  }

  const out: CategoryRule[] = [];
  for (const [fam, set] of Object.entries(buckets)) {
    const levels = Array.from(set);
    const defaultRisk: RiskLevel =
      levels.includes("High") ? "High" : levels.includes("Non-risk") ? "Non-risk" : "Unknown";
    if (defaultRisk === "Unknown") continue;
    out.push({ key: fam, scope: "Family", defaultRisk, comment: "Imported from Settings (Table 2)" });
  }
  return out;
}

function normalizeJsonRowsToFactRows(rows: any[]): FactRow[] {
  const pick = (obj: any, aliases: string[]) => {
    for (const a of aliases) {
      if (obj?.[a] !== undefined) return obj[a];
      // try case-insensitive key match
      const hit = Object.keys(obj || {}).find((k) => k.toLowerCase() === a.toLowerCase());
      if (hit) return obj[hit];
    }
    return null;
  };

  const out: FactRow[] = [];
  for (const obj of rows) {
    if (!obj || typeof obj !== "object") continue;

    const supplierCode = normCode(
      pick(obj, ["supplier_code_erp", "supplier_code", "Supplier Code", "Supplier nr", "Supplier Nr"])
    );
    const supplierName = safeStr(
      pick(obj, ["Grouping Supplier", "grouping supplier", "supplier_name", "Supplier Name", "Name"])
    );

    if (!supplierCode && !supplierName) continue;

    out.push({
      supplierName,
      supplierCode,
      country: safeStr(pick(obj, ["Country"])),
      entity: safeStr(pick(obj, ["Entity"])),
      year: pick(obj, ["Year"]) ?? "",
      category: safeStr(pick(obj, ["Europe Catman category", "Europe Catman Category"])),
      family: safeStr(pick(obj, ["FAMILY NAME", "Family Name", "FAMILY"])),
      subFamily: safeStr(pick(obj, ["SUB-FAMILY NAME", "Sub-Family Name", "Sub Family Name"])),
      spend: toNum(pick(obj, ["Spend", "SUM_SPEND", "Sum Spend"])),
      po: toNum(pick(obj, ["# PO", "PO", "PO count"])),
      riskFlag: safeStr(pick(obj, ["RIsk", "Risk", "Risk Evolution"])),
      status: safeStr(pick(obj, ["Status"])),
      completion: safeStr(pick(obj, ["Completion status", "Completion Status"])),
    });
  }
  return out;
}

function pickRowsFromUnknownJson(parsed: any): any[] {
  if (Array.isArray(parsed)) return parsed;
  if (!parsed || typeof parsed !== "object") return [];
  // common export pattern: { "Лист1": [...], ... }
  if (Array.isArray((parsed as any)["Лист1"])) return (parsed as any)["Лист1"];
  // otherwise: pick the first array-of-objects property
  for (const k of Object.keys(parsed)) {
    const v = (parsed as any)[k];
    if (Array.isArray(v) && v.length && typeof v[0] === "object") return v;
  }
  return [];
}

// -----------------------------
// Derivations
// -----------------------------

function buildSupplierMaster(
  factRows: FactRow[],
  overrides: Record<string, SupplierOverride>,
  categoryRules: CategoryRule[],
  activityLog: LogEntry[]
): SupplierMaster[] {
  const byCode: Record<string, FactRow[]> = {};
  for (const r of factRows) {
    const code = normCode(r.supplierCode);
    if (!code) continue;
    byCode[code] = byCode[code] || [];
    byCode[code].push(r);
  }

  // fast lookup for policy layer
  const ruleIndex = new Map<string, CategoryRule>();
  for (const rule of categoryRules) {
    const k = `${rule.scope}:${safeStr(rule.key).toLowerCase()}`;
    ruleIndex.set(k, rule);
  }

  const lastTouchByCode = new Map<string, string>();
  for (const e of activityLog) {
    const code = safeStr(e.details?.supplierCode);
    if (code) lastTouchByCode.set(code, e.ts);
  }

  const result: SupplierMaster[] = [];

  for (const code of Object.keys(byCode)) {
    const rows = byCode[code];

    // candidates by frequency
    const counts: Record<string, number> = {};
    for (const r of rows) {
      const nm = safeStr(r.supplierName);
      if (!nm) continue;
      counts[nm] = (counts[nm] || 0) + 1;
    }
    const candidates = Object.entries(counts)
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count);

    const autoCanonical = pickCanonicalByFrequency(candidates) || "(missing name)";

    const ov = overrides[code];

    const flags = rows.map((r) => r.riskFlag);
    const dataRisk = riskFromFlags(flags);

    // policy hints (Category/Family rules imported from Settings or added manually)
    const policySignals: RiskLevel[] = [];
    for (const r of rows) {
      const cat = safeStr(r.category);
      const fam = safeStr(r.family);
      if (cat) {
        const rule = ruleIndex.get(`Category:${cat.toLowerCase()}`);
        if (rule) policySignals.push(rule.defaultRisk);
      }
      if (fam) {
        const rule = ruleIndex.get(`Family:${fam.toLowerCase()}`);
        if (rule) policySignals.push(rule.defaultRisk);
      }
    }
    const policyRisk: RiskLevel =
      policySignals.includes("High") ? "High" : policySignals.includes("Non-risk") ? "Non-risk" : "Unknown";

    // Hierarchy of truth for Risk:
    // 1) Supplier overrides (human decision)
    // 2) Data flags (Raw / Risk Evaluation Overview)
    // 3) Policy rules (Settings list) only when data is Unknown
    const risk: RiskLevel = ov?.risk ?? (dataRisk !== "Unknown" ? dataRisk : policyRisk);

    // "Evaluated" means we have a decision that is not Unknown
    const evaluated =
      evaluatedFromFlags(flags) ||
      (ov?.risk !== undefined && ov?.risk !== "Unknown") ||
      (dataRisk === "Unknown" && policyRisk !== "Unknown");

    // Contract status: override wins, else infer from status strings
    const statusStrings = rows.map((r) => r.status).filter(Boolean) as string[];
    const normalized = statusStrings.map((s) => normalizeContractStatus(s));

    const inferredContract: ContractStatus =
      normalized.includes("Not compliant")
        ? "Not compliant"
        : normalized.includes("Signed")
          ? "Signed"
          : normalized.includes("Sent")
            ? "Sent"
            : normalized.includes("Review")
              ? "Review"
              : "Not sent";

    const contractNeeded = risk === "High";
    const contractStatus: ContractStatus = contractNeeded ? (ov?.contractStatus ?? inferredContract) : "N/A";

    const countries = uniq(rows.map((r) => safeStr(r.country)).filter(Boolean));
    const categories = uniq(rows.map((r) => safeStr(r.category)).filter(Boolean));
    const families = uniq(rows.map((r) => safeStr(r.family)).filter(Boolean));
    const subFamilies = uniq(rows.map((r) => safeStr(r.subFamily)).filter(Boolean));

    const totalSpend = rows.reduce((acc, r) => acc + (r.spend ?? 0), 0);
    const totalPO = rows.reduce((acc, r) => acc + (r.po ?? 0), 0);

    const canonicalName = ov?.canonicalName ?? autoCanonical;

    result.push({
      code,
      canonicalName,
      nameCandidates: candidates,
      countries,
      categories,
      families,
      subFamilies,
      totalSpend,
      totalPO,
      risk,
      evaluated,
      contractNeeded,
      contractStatus,
      lastTouch: lastTouchByCode.get(code),
    });
  }

  return result.sort((a, b) => b.totalSpend - a.totalSpend);
}

function buildDuplicates(suppliers: SupplierMaster[]) {
  return suppliers
    .filter((s) => s.nameCandidates.length > 1)
    .map((s) => {
      const recommended = pickCanonicalByFrequency(s.nameCandidates) || s.canonicalName;
      return {
        code: s.code,
        candidates: s.nameCandidates,
        recommended,
        current: s.canonicalName,
      };
    });
}

function buildCategoryMetrics(factRows: FactRow[], suppliers: SupplierMaster[]) {
  const riskByCode = new Map<string, RiskLevel>();
  for (const s of suppliers) riskByCode.set(s.code, s.risk);

  const by: Record<
    string,
    { supplierSet: Set<string>; highSet: Set<string>; spend: number; highSpend: number; po: number; highPO: number }
  > = {};

  for (const r of factRows) {
    const cat = safeStr(r.category) || "(no category)";
    const code = normCode(r.supplierCode);
    if (!by[cat]) by[cat] = { supplierSet: new Set(), highSet: new Set(), spend: 0, highSpend: 0, po: 0, highPO: 0 };

    const entry = by[cat];
    if (code) {
      entry.supplierSet.add(code);
      if (riskByCode.get(code) === "High") entry.highSet.add(code);
    }

    const spend = r.spend ?? 0;
    const po = r.po ?? 0;
    entry.spend += spend;
    entry.po += po;

    if (code && riskByCode.get(code) === "High") {
      entry.highSpend += spend;
      entry.highPO += po;
    }
  }

  return Object.entries(by)
    .map(([category, v]) => ({
      category,
      suppliers: v.supplierSet.size,
      highRiskSuppliers: v.highSet.size,
      riskShare: v.supplierSet.size ? v.highSet.size / v.supplierSet.size : 0,
      totalSpend: v.spend,
      highRiskSpend: v.highSpend,
      totalPO: v.po,
      highRiskPO: v.highPO,
    }))
    .sort((a, b) => b.highRiskSuppliers - a.highRiskSuppliers);
}

function buildCountryMetrics(factRows: FactRow[], suppliers: SupplierMaster[]) {
  const riskByCode = new Map<string, RiskLevel>();
  for (const s of suppliers) riskByCode.set(s.code, s.risk);

  const by: Record<
    string,
    { supplierSet: Set<string>; highSet: Set<string>; spend: number; highSpend: number; po: number; highPO: number }
  > = {};

  for (const r of factRows) {
    const country = safeStr(r.country) || "(unknown)";
    const code = normCode(r.supplierCode);
    if (!by[country]) by[country] = { supplierSet: new Set(), highSet: new Set(), spend: 0, highSpend: 0, po: 0, highPO: 0 };

    const entry = by[country];
    if (code) {
      entry.supplierSet.add(code);
      if (riskByCode.get(code) === "High") entry.highSet.add(code);
    }

    const spend = r.spend ?? 0;
    const po = r.po ?? 0;
    entry.spend += spend;
    entry.po += po;

    if (code && riskByCode.get(code) === "High") {
      entry.highSpend += spend;
      entry.highPO += po;
    }
  }

  return Object.entries(by)
    .map(([country, v]) => ({
      country,
      suppliers: v.supplierSet.size,
      highRiskSuppliers: v.highSet.size,
      totalSpend: v.spend,
      highRiskSpend: v.highSpend,
      totalPO: v.po,
      highRiskPO: v.highPO,
      riskShare: v.supplierSet.size ? v.highSet.size / v.supplierSet.size : 0,
    }))
    .sort((a, b) => b.highRiskSuppliers - a.highRiskSuppliers);
}

function fmtMoney(n: number) {
  const abs = Math.abs(n);
  const sign = n < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${abs.toFixed(0)}`;
}

function fmtDate(d: string) {
  try {
    const dt = new Date(d);
    return dt.toLocaleString();
  } catch {
    return d;
  }
}

// -----------------------------
// UI components
// -----------------------------

function RiskBadge({ risk }: { risk: RiskLevel }) {
  if (risk === "High") return <Badge variant="destructive">High risk</Badge>;
  if (risk === "Non-risk") return <Badge variant="secondary">Non-risk</Badge>;
  return <Badge variant="outline">Unknown</Badge>;
}

function ContractBadge({ status }: { status: ContractStatus }) {
  if (status === "Signed") return <Badge variant="secondary">Signed</Badge>;
  if (status === "Sent") return <Badge variant="outline">Sent</Badge>;
  if (status === "Not compliant") return <Badge variant="destructive">Not compliant</Badge>;
  if (status === "Review") return <Badge variant="outline">Review</Badge>;
  if (status === "N/A") return <Badge variant="secondary">N/A</Badge>;
  return <Badge variant="outline">Not sent</Badge>;
}

function EmptyState({ title, subtitle }: { title: string; subtitle?: string }) {
  return (
    <Card>
      <CardContent className="py-10 text-center">
        <div className="mx-auto mb-3 w-fit rounded-full bg-muted p-3">
          <AlertCircle className="h-5 w-5" />
        </div>
        <div className="text-lg font-semibold">{title}</div>
        {subtitle ? <div className="mt-1 text-sm text-muted-foreground">{subtitle}</div> : null}
      </CardContent>
    </Card>
  );
}

// -----------------------------
// Main App
// -----------------------------

export default function SupplierRiskOpsDashboard() {
  const [db, setDB] = useState<PersistedDB>(() => loadDB());
  const [actor, setActor] = useState("Hero");
  const [activeTab, setActiveTab] = useState("overview");

  // filters
  const [q, setQ] = useState("");
  const [drillCategory, setDrillCategory] = useState<string | null>(null);
  const [drillCountry, setDrillCountry] = useState<string | null>(null);
  const [riskFilter, setRiskFilter] = useState<RiskLevel | "All">("All");
  const [evalFilter, setEvalFilter] = useState<"All" | "Evaluated" | "Not evaluated">("All");
  const [contractFilter, setContractFilter] = useState<ContractStatus | "All">("All");
  const [categoryFilter, setCategoryFilter] = useState<string | "All">("All");

  // bulk
  const [bulkCodes, setBulkCodes] = useState("");
  const [bulkRisk, setBulkRisk] = useState<RiskLevel>("High");
  const [bulkContract, setBulkContract] = useState<ContractStatus>("Sent");
  const [bulkCanonicalName, setBulkCanonicalName] = useState("");

  // rule editor
  const [newRuleScope, setNewRuleScope] = useState<CategoryRule["scope"]>("Category");
  const [newRuleKey, setNewRuleKey] = useState("");
  const [newRuleRisk, setNewRuleRisk] = useState<RiskLevel>("High");
  const [newRuleComment, setNewRuleComment] = useState("");

  // tasks
  const [taskDate, setTaskDate] = useState(() => new Date().toISOString().slice(0, 10));
  const [taskOwner, setTaskOwner] = useState(actor);
  const [taskTitle, setTaskTitle] = useState("");
  const [taskNote, setTaskNote] = useState("");
  const [taskSupplierCode, setTaskSupplierCode] = useState("");

  const fileInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    saveDB(db);
  }, [db]);

  const suppliers = useMemo(
    () => buildSupplierMaster(db.factRows, db.overrides, db.categoryRules, db.log),
    [db.factRows, db.overrides, db.categoryRules, db.log]
  );

  const duplicates = useMemo(() => buildDuplicates(suppliers), [suppliers]);
  const categoryMetrics = useMemo(() => buildCategoryMetrics(db.factRows, suppliers), [db.factRows, suppliers]);
  const countryMetrics = useMemo(() => buildCountryMetrics(db.factRows, suppliers), [db.factRows, suppliers]);
  const categories = useMemo(() => ["All", ...uniq(categoryMetrics.map((c) => c.category)).sort()], [categoryMetrics]);

  const kpis = useMemo(() => {
    const total = suppliers.length;
    const high = suppliers.filter((s) => s.risk === "High").length;
    const signed = suppliers.filter((s) => s.contractStatus === "Signed").length;
    const sent = suppliers.filter((s) => s.contractStatus === "Sent").length;
    const notEval = suppliers.filter((s) => !s.evaluated).length;
    const completion = high ? signed / high : 0;
    const dqDup = duplicates.length;
    return { total, high, signed, sent, notEval, completion, dqDup };
  }, [suppliers, duplicates]);

  const funnelData = useMemo(() => {
    const high = suppliers.filter((s) => s.risk === "High").length;
    const signed = suppliers.filter((s) => s.contractStatus === "Signed").length;
    const sent = suppliers.filter((s) => s.contractStatus === "Sent").length;
    const pending = Math.max(high - signed, 0);
    return [
      { stage: "High risk", value: high },
      { stage: "Sent", value: sent },
      { stage: "Signed", value: signed },
      { stage: "Pending", value: pending },
    ];
  }, [suppliers]);

  const topRiskyByCount = useMemo(() => {
    return [...categoryMetrics]
      .filter((c) => c.suppliers >= 10)
      .sort((a, b) => b.highRiskSuppliers - a.highRiskSuppliers)
      .slice(0, 10);
  }, [categoryMetrics]);

  const topRiskyBySpend = useMemo(() => {
    return [...categoryMetrics]
      .filter((c) => Math.abs(c.totalSpend) > 0)
      .sort((a, b) => b.highRiskSpend - a.highRiskSpend)
      .slice(0, 10);
  }, [categoryMetrics]);

  const topCountriesByCount = useMemo(() => {
    return [...countryMetrics].sort((a, b) => b.suppliers - a.suppliers).slice(0, 10);
  }, [countryMetrics]);

  const topCountriesBySpend = useMemo(() => {
    return [...countryMetrics].sort((a, b) => b.totalSpend - a.totalSpend).slice(0, 10);
  }, [countryMetrics]);

  const riskMix = useMemo(() => {
    const buckets: Record<RiskLevel, { suppliers: number; spend: number }> = {
      High: { suppliers: 0, spend: 0 },
      "Non-risk": { suppliers: 0, spend: 0 },
      Unknown: { suppliers: 0, spend: 0 },
    };
    for (const s of suppliers) {
      buckets[s.risk].suppliers += 1;
      buckets[s.risk].spend += s.totalSpend;
    }
    return (Object.keys(buckets) as RiskLevel[]).map((r) => ({
      risk: r,
      suppliers: buckets[r].suppliers,
      spend: buckets[r].spend,
    }));
  }, [suppliers]);
  const supplierByCode = useMemo(() => {
    const m = new Map<string, SupplierMaster>();
    for (const s of suppliers) m.set(s.code, s);
    return m;
  }, [suppliers]);

  const drillSuppliers = useMemo(() => {
    if (!drillCategory) return [] as any[];
    const by: Record<string, { spend: number; po: number }> = {};
    for (const r of db.factRows) {
      if (safeStr(r.category) !== drillCategory) continue;
      const code = normCode(r.supplierCode);
      if (!code) continue;
      by[code] = by[code] || { spend: 0, po: 0 };
      by[code].spend += r.spend ?? 0;
      by[code].po += r.po ?? 0;
    }

    return Object.entries(by)
      .map(([code, v]) => {
        const s = supplierByCode.get(code);
        return {
          code,
          canonicalName: s?.canonicalName ?? "(missing name)",
          risk: s?.risk ?? "Unknown",
          contractStatus: s?.contractStatus ?? "N/A",
          spendInSlice: v.spend,
          poInSlice: v.po,
          totalSpend: s?.totalSpend ?? v.spend,
          totalPO: s?.totalPO ?? v.po,
          categories: s?.categories ?? [drillCategory],
        };
      })
      .sort((a: any, b: any) => b.spendInSlice - a.spendInSlice)
      .slice(0, 500);
  }, [drillCategory, db.factRows, supplierByCode]);

  const drillSuppliersByCountry = useMemo(() => {
    if (!drillCountry) return [] as any[];
    const by: Record<string, { spend: number; po: number }> = {};
    for (const r of db.factRows) {
      const c = safeStr(r.country) || "(unknown)";
      if (c !== drillCountry) continue;
      const code = normCode(r.supplierCode);
      if (!code) continue;
      by[code] = by[code] || { spend: 0, po: 0 };
      by[code].spend += r.spend ?? 0;
      by[code].po += r.po ?? 0;
    }

    return Object.entries(by)
      .map(([code, v]) => {
        const s = supplierByCode.get(code);
        return {
          code,
          canonicalName: s?.canonicalName ?? "(missing name)",
          risk: s?.risk ?? "Unknown",
          contractStatus: s?.contractStatus ?? "N/A",
          spendInSlice: v.spend,
          poInSlice: v.po,
          totalSpend: s?.totalSpend ?? v.spend,
          totalPO: s?.totalPO ?? v.po,
          categories: s?.categories ?? [],
        };
      })
      .sort((a: any, b: any) => b.spendInSlice - a.spendInSlice)
      .slice(0, 500);
  }, [drillCountry, db.factRows, supplierByCode]);

  const supplierFiltered = useMemo(() => {
    const needle = q.trim().toLowerCase();
    return suppliers
      .filter((s) => {
        if (riskFilter !== "All" && s.risk !== riskFilter) return false;
        if (evalFilter === "Evaluated" && !s.evaluated) return false;
        if (evalFilter === "Not evaluated" && s.evaluated) return false;
        if (contractFilter !== "All" && s.contractStatus !== contractFilter) return false;
        if (categoryFilter !== "All" && !s.categories.includes(categoryFilter)) return false;
        if (!needle) return true;
        return (
          s.code.toLowerCase().includes(needle) ||
          s.canonicalName.toLowerCase().includes(needle) ||
          s.categories.some((c) => c.toLowerCase().includes(needle)) ||
          s.families.some((f) => f.toLowerCase().includes(needle))
        );
      })
      .slice(0, 1500); // guardrail for UI
  }, [suppliers, q, riskFilter, evalFilter, contractFilter, categoryFilter]);

  const worklist = useMemo(() => {
    // Fast Action list: High risk and not signed
    return suppliers
      .filter((s) => s.risk === "High" && s.contractStatus !== "Signed")
      .sort((a, b) => b.totalSpend - a.totalSpend)
      .slice(0, 200);
  }, [suppliers]);

  function pushLog(entry: Omit<LogEntry, "id" | "ts" | "actor">) {
    const e: LogEntry = { id: uuid(), ts: nowIso(), actor, ...entry };
    setDB((prev) => ({ ...prev, log: [e, ...prev.log] }));
  }
  async function onImportXlsx(file: File) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });

    const sheetNames = wb.SheetNames;

    const findSheet = (predicate: (n: string) => boolean) => sheetNames.find(predicate);

    const rawName = findSheet((n) => n.toLowerCase() === "raw" || n.toLowerCase().includes("raw"));
    const metaName = findSheet((n) => n.toLowerCase() === "metadatabase" || n.toLowerCase().includes("metadata"));
    const reoName = findSheet((n) => n.toLowerCase().includes("risk evaluation overview"));
    const settingsName = findSheet((n) => n.toLowerCase() === "settings" || n.toLowerCase().startsWith("settings"));

    const tryParse = (name: string | undefined, required: string[]) => {
      if (!name) return null;
      const ws = wb.Sheets[name];
      if (!ws) return null;
      return parseFactSheet(ws, required);
    };

    // Raw is the operational truth table (already contains Grouping Supplier, Risk, Status, Spend, PO)
    const raw = tryParse(rawName, ["Grouping Supplier", "supplier_code_erp", "Europe Catman category", "FAMILY NAME", "Spend", "# PO", "Risk", "Status"]);
    const meta = tryParse(metaName, ["supplier_name", "supplier_code", "Europe Catman category", "FAMILY NAME", "Spend", "# PO"]);
    const reo = reoName && wb.Sheets[reoName] ? parseRiskEvalOverview(wb.Sheets[reoName]) : null;

    // Policy rules from Settings (Family risk list)
    const settingsRules = settingsName && wb.Sheets[settingsName] ? parseFamilyRiskRulesFromSettings(wb.Sheets[settingsName]) : [];

    const base = (raw && raw.length ? raw : meta && meta.length ? meta : reo && reo.length ? reo : []) as FactRow[];

    // Overlay risk/completion from Risk Evaluation Overview by Supplier Code (more stable than row-level matching)
    let merged = base;
    if (reo && reo.length && base.length) {
      const bucket: Record<string, Set<string>> = {};
      const completionBucket: Record<string, Set<string>> = {};

      for (const r of reo) {
        const code = normCode(r.supplierCode);
        if (!code) continue;
        bucket[code] = bucket[code] || new Set<string>();
        const rf = safeStr(r.riskFlag);
        if (rf) bucket[code].add(rf);

        const comp = safeStr(r.completion);
        if (comp) {
          completionBucket[code] = completionBucket[code] || new Set<string>();
          completionBucket[code].add(comp);
        }
      }

      const pickRisk = (set: Set<string>) => {
        const vals = Array.from(set).map((v) => safeStr(v).toUpperCase());
        if (vals.some((v) => v === "YES")) return "Yes";
        if (vals.some((v) => v === "NO")) return "No";
        if (vals.some((v) => v.includes("#REF"))) return "#REF!";
        // fallback (keep original casing from set)
        return Array.from(set)[0] ?? "";
      };

      const pickCompletion = (set: Set<string>) => Array.from(set)[0] ?? "";

      merged = base.map((r) => {
        const code = normCode(r.supplierCode);
        const riskSet = code ? bucket[code] : undefined;
        const compSet = code ? completionBucket[code] : undefined;

        return {
          ...r,
          supplierCode: code,
          riskFlag: riskSet && riskSet.size ? pickRisk(riskSet) : r.riskFlag,
          completion: compSet && compSet.size ? pickCompletion(compSet) : r.completion,
        };
      });
    } else {
      merged = base.map((r) => ({ ...r, supplierCode: normCode(r.supplierCode) }));
    }

    setDB((prev) => ({
      ...prev,
      factRows: merged,
      categoryRules: mergeCategoryRules(prev.categoryRules, settingsRules),
    }));

    pushLog({
      type: "IMPORT",
      summary: `Imported XLSX: ${file.name} (${merged.length} rows)`,
      details: {
        fileName: file.name,
        sheets: sheetNames,
        rows: merged.length,
        baseSheet: rawName && raw?.length ? rawName : metaName && meta?.length ? metaName : reoName ?? "unknown",
        importedFamilyRules: settingsRules.length,
      },
    });

    setActiveTab("overview");
  }


  function exportDB() {
    const payload = JSON.stringify(db, null, 2);
    const blob = new Blob([payload], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `supplier-risk-ops-db-${new Date().toISOString().slice(0, 10)}.json`;
    a.click();
    URL.revokeObjectURL(url);
    pushLog({ type: "RESET", summary: "Exported DB snapshot", details: { size: payload.length } });
  }
  async function importDBJson(file: File) {
    const txt = await file.text();
    const parsed = JSON.parse(txt);

    const isSnapshot =
      parsed &&
      typeof parsed === "object" &&
      !Array.isArray(parsed) &&
      ("factRows" in parsed || "overrides" in parsed || "categoryRules" in parsed || "tasks" in parsed || "log" in parsed);

    if (isSnapshot) {
      const next: PersistedDB = {
        factRows: Array.isArray((parsed as any).factRows) ? (parsed as any).factRows : [],
        overrides: (parsed as any).overrides ?? {},
        categoryRules: Array.isArray((parsed as any).categoryRules) ? (parsed as any).categoryRules : [],
        tasks: Array.isArray((parsed as any).tasks) ? (parsed as any).tasks : [],
        log: Array.isArray((parsed as any).log) ? (parsed as any).log : [],
      };
      setDB(next);
      pushLog({ type: "IMPORT", summary: `Imported DB snapshot: ${file.name}`, details: { fileName: file.name } });
      setActiveTab("overview");
      return;
    }

    // Otherwise treat it as "Raw-like" data exported to JSON (array of objects)
    const rows = pickRowsFromUnknownJson(parsed);
    const factRows = normalizeJsonRowsToFactRows(rows);

    setDB((prev) => ({ ...prev, factRows }));
    pushLog({
      type: "IMPORT",
      summary: `Imported JSON rows: ${file.name} (${factRows.length} rows)`,
      details: { fileName: file.name, rows: factRows.length },
    });
    setActiveTab("overview");
  }


  function resetAll() {
    setDB({ factRows: [], overrides: {}, categoryRules: [], tasks: [], log: [] });
    pushLog({ type: "RESET", summary: "Reset dashboard database", details: {} });
    setActiveTab("overview");
  }

  function parseCodes(text: string) {
    return uniq(
      text
        .split(/\s|,|;|\n|\t/)
        .map((x) => normCode(x))
        .filter(Boolean)
    );
  }

  function bulkApplyRisk() {
    const codes = parseCodes(bulkCodes);
    if (!codes.length) return;

    setDB((prev) => {
      const next = { ...prev.overrides };
      for (const c of codes) {
        next[c] = { ...(next[c] || {}), risk: bulkRisk };
      }
      return { ...prev, overrides: next };
    });

    pushLog({
      type: "BULK_UPDATE",
      summary: `Bulk risk set: ${bulkRisk} for ${codes.length} suppliers`,
      details: { action: "risk", risk: bulkRisk, count: codes.length, sample: codes.slice(0, 20) },
    });
  }

  function bulkApplyContractStatus() {
    const codes = parseCodes(bulkCodes);
    if (!codes.length) return;

    setDB((prev) => {
      const next = { ...prev.overrides };
      for (const c of codes) {
        next[c] = { ...(next[c] || {}), contractStatus: bulkContract };
      }
      return { ...prev, overrides: next };
    });

    pushLog({
      type: "BULK_UPDATE",
      summary: `Bulk contract status: ${bulkContract} for ${codes.length} suppliers`,
      details: { action: "contractStatus", status: bulkContract, count: codes.length, sample: codes.slice(0, 20) },
    });
  }

  function bulkApplyCanonicalName() {
    const codes = parseCodes(bulkCodes);
    const name = safeStr(bulkCanonicalName);
    if (!codes.length || !name) return;

    setDB((prev) => {
      const next = { ...prev.overrides };
      for (const c of codes) {
        next[c] = { ...(next[c] || {}), canonicalName: name };
      }
      return { ...prev, overrides: next };
    });

    pushLog({
      type: "BULK_UPDATE",
      summary: `Bulk canonical name set for ${codes.length} suppliers`,
      details: { action: "canonicalName", name, count: codes.length, sample: codes.slice(0, 20) },
    });
  }

  function setCanonical(code: string, name: string) {
    setDB((prev) => ({
      ...prev,
      overrides: {
        ...prev.overrides,
        [code]: { ...(prev.overrides[code] || {}), canonicalName: name },
      },
    }));

    pushLog({
      type: "CANONICAL_DECISION",
      summary: `Canonical name fixed for ${code}`,
      details: { supplierCode: code, canonicalName: name },
    });
  }

  function setSupplierOverride(code: string, patch: Partial<SupplierOverride>) {
    setDB((prev) => ({
      ...prev,
      overrides: {
        ...prev.overrides,
        [code]: { ...(prev.overrides[code] || {}), ...patch },
      },
    }));

    pushLog({
      type: "SUPPLIER_OVERRIDE",
      summary: `Supplier override updated: ${code}`,
      details: { supplierCode: code, patch },
    });
  }

  function addRule() {
    const key = safeStr(newRuleKey);
    if (!key) return;
    const rule: CategoryRule = {
      key,
      scope: newRuleScope,
      defaultRisk: newRuleRisk,
      comment: safeStr(newRuleComment) || undefined,
    };
    setDB((prev) => ({ ...prev, categoryRules: [rule, ...prev.categoryRules] }));
    pushLog({ type: "CATEGORY_RULE", summary: `Added ${newRuleScope} rule: ${key} -> ${newRuleRisk}`, details: rule });
    setNewRuleKey("");
    setNewRuleComment("");
  }

  function deleteRule(idx: number) {
    setDB((prev) => {
      const copy = [...prev.categoryRules];
      const removed = copy.splice(idx, 1)[0];
      pushLog({ type: "CATEGORY_RULE", summary: `Deleted rule: ${removed.scope} ${removed.key}`, details: removed });
      return { ...prev, categoryRules: copy };
    });
  }

  function addTask() {
    const title = safeStr(taskTitle);
    if (!title) return;
    const t: Task = {
      id: uuid(),
      date: taskDate,
      owner: safeStr(taskOwner) || actor,
      title,
      note: safeStr(taskNote) || undefined,
      supplierCode: safeStr(taskSupplierCode) || undefined,
      status: "todo",
    };
    setDB((prev) => ({ ...prev, tasks: [t, ...prev.tasks] }));
    pushLog({ type: "TASK", summary: `Task added (${t.date}): ${t.title}`, details: t });
    setTaskTitle("");
    setTaskNote("");
    setTaskSupplierCode("");
  }

  function toggleTask(id: string) {
    setDB((prev) => {
      const tasks = prev.tasks.map((t) =>
        t.id === id
          ? { ...t, status: (t.status === "todo" ? "done" : "todo") as Task["status"] }
          : t,
      );
      const updated = tasks.find((t) => t.id === id);
      pushLog({ type: "TASK", summary: `Task updated: ${updated?.title}`, details: updated });
      return { ...prev, tasks };
    });
  }

  function deleteTask(id: string) {
    setDB((prev) => {
      const removed = prev.tasks.find((t) => t.id === id);
      const tasks = prev.tasks.filter((t) => t.id !== id);
      pushLog({ type: "TASK", summary: `Task deleted: ${removed?.title ?? id}`, details: removed });
      return { ...prev, tasks };
    });
  }

  const tasksByDate = useMemo(() => {
    const by: Record<string, Task[]> = {};
    for (const t of db.tasks) {
      by[t.date] = by[t.date] || [];
      by[t.date].push(t);
    }
    return by;
  }, [db.tasks]);

  const calendarDays = useMemo(() => {
    // basic month grid for current taskDate month
    const d = new Date(taskDate + "T00:00:00");
    const year = d.getFullYear();
    const month = d.getMonth();
    const first = new Date(year, month, 1);
    const last = new Date(year, month + 1, 0);
    const startWeekday = first.getDay(); // 0 Sun
    const daysInMonth = last.getDate();

    const cells: { date: string; day: number; inMonth: boolean }[] = [];
    // pad previous
    for (let i = 0; i < startWeekday; i++) {
      const padDate = new Date(year, month, -(startWeekday - 1 - i));
      cells.push({ date: padDate.toISOString().slice(0, 10), day: padDate.getDate(), inMonth: false });
    }
    for (let day = 1; day <= daysInMonth; day++) {
      const dt = new Date(year, month, day);
      cells.push({ date: dt.toISOString().slice(0, 10), day, inMonth: true });
    }
    // pad next to complete weeks
    while (cells.length % 7 !== 0) {
      const lastCellDate = new Date(cells[cells.length - 1].date + "T00:00:00");
      const next = new Date(lastCellDate);
      next.setDate(lastCellDate.getDate() + 1);
      cells.push({ date: next.toISOString().slice(0, 10), day: next.getDate(), inMonth: false });
    }
    return cells;
  }, [taskDate]);

  // -----------------------------
  // Render
  // -----------------------------

  return (
    <div className="min-h-screen bg-background">
      <div className="border-b bg-background/80 backdrop-blur">
        <div className="mx-auto flex max-w-7xl items-center justify-between gap-3 p-4">
          <div className="flex items-center gap-3">
            <div className="flex h-10 w-10 items-center justify-center rounded-2xl bg-muted">
              <ShieldAlert className="h-5 w-5" />
            </div>
            <div>
              <div className="text-lg font-semibold">Supplier Risk Ops Dashboard</div>
              <div className="text-xs text-muted-foreground">Single source of truth • Bulk actions • Audit log • Calendar</div>
            </div>
          </div>

          <div className="flex items-center gap-2">
            <div className="hidden items-center gap-2 md:flex">
              <span className="text-xs text-muted-foreground">Actor</span>
              <Input value={actor} onChange={(e) => setActor(e.target.value)} className="h-9 w-[160px]" />
            </div>

            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.json"
              className="hidden"
              onChange={(e) => {
                const f = e.target.files?.[0];
                if (!f) return;
                if (f.name.toLowerCase().endsWith(".json")) {
                  importDBJson(f);
                } else {
                  onImportXlsx(f);
                }
                e.currentTarget.value = "";
              }}
            />

            <Button variant="secondary" className="gap-2" onClick={() => fileInputRef.current?.click()}>
              <Upload className="h-4 w-4" /> Import XLSX/JSON
            </Button>
            <Button variant="outline" className="gap-2" onClick={exportDB}>
              <Download className="h-4 w-4" /> Export DB
            </Button>

            <Dialog>
              <DialogTrigger asChild>
                <Button variant="destructive" className="gap-2">
                  <Trash2 className="h-4 w-4" /> Reset
                </Button>
              </DialogTrigger>
              <DialogContent>
                <DialogHeader>
                  <DialogTitle>Reset local database?</DialogTitle>
                </DialogHeader>
                <div className="text-sm text-muted-foreground">
                  This will wipe imported data, overrides, rules, tasks, and log from localStorage.
                </div>
                <div className="flex justify-end gap-2">
                  <Button variant="outline" type="button">
                    Cancel
                  </Button>
                  <Button
                    variant="destructive"
                    onClick={() => {
                      resetAll();
                    }}
                  >
                    Confirm reset
                  </Button>
                </div>
              </DialogContent>
            </Dialog>
          </div>
        </div>
      </div>

      <div className="mx-auto max-w-7xl p-4">
        <Tabs value={activeTab} onValueChange={setActiveTab}>
          <TabsList className="grid w-full grid-cols-2 gap-2 md:grid-cols-7">
            <TabsTrigger value="overview" className="gap-2">
              <BarChart3 className="h-4 w-4" /> Overview
            </TabsTrigger>
            <TabsTrigger value="suppliers" className="gap-2">
              <Users className="h-4 w-4" /> Suppliers
            </TabsTrigger>
            <TabsTrigger value="categories" className="gap-2">
              <Database className="h-4 w-4" /> Categories
            </TabsTrigger>
            <TabsTrigger value="duplicates" className="gap-2">
              <Split className="h-4 w-4" /> Duplicates
            </TabsTrigger>
            <TabsTrigger value="bulk" className="gap-2">
              <FileUp className="h-4 w-4" /> Bulk
            </TabsTrigger>
            <TabsTrigger value="log" className="gap-2">
              <ClipboardList className="h-4 w-4" /> Log
            </TabsTrigger>
            <TabsTrigger value="calendar" className="gap-2">
              <CalendarDays className="h-4 w-4" /> Calendar
            </TabsTrigger>
          </TabsList>

          <TabsContent value="overview" className="mt-4 space-y-4">
            {db.factRows.length === 0 ? (
              <EmptyState title="No data loaded" subtitle="Import your XLSX tracker (recommended) or a DB snapshot (JSON)." />
            ) : (
              <>
                <div className="grid gap-3 md:grid-cols-6">
                  <Card className="md:col-span-2">
                    <CardHeader className="pb-2">
                      <CardTitle className="flex items-center gap-2 text-base">
                        <Database className="h-4 w-4" /> Supplier base
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-3xl font-semibold">{kpis.total}</div>
                      <div className="mt-1 text-sm text-muted-foreground">Unique supplier codes</div>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader className="pb-2">
                      <CardTitle className="flex items-center gap-2 text-base">
                        <ShieldAlert className="h-4 w-4" /> High risk
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-3xl font-semibold">{kpis.high}</div>
                      <div className="mt-1 text-sm text-muted-foreground">Contract required</div>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader className="pb-2">
                      <CardTitle className="flex items-center gap-2 text-base">
                        <CheckCircle2 className="h-4 w-4" /> Signed
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-3xl font-semibold">{kpis.signed}</div>
                      <div className="mt-1 text-sm text-muted-foreground">Agreements signed</div>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader className="pb-2">
                      <CardTitle className="flex items-center gap-2 text-base">
                        <FileUp className="h-4 w-4" /> Not evaluated
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-3xl font-semibold">{kpis.notEval}</div>
                      <div className="mt-1 text-sm text-muted-foreground">Needs decision</div>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader className="pb-2">
                      <CardTitle className="flex items-center gap-2 text-base">
                        <Split className="h-4 w-4" /> Duplicates
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-3xl font-semibold">{kpis.dqDup}</div>
                      <div className="mt-1 text-sm text-muted-foreground">Code → multiple names</div>
                    </CardContent>
                  </Card>
                </div>

                <div className="grid gap-3 md:grid-cols-2">
                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Funnel</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[280px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart data={funnelData}>
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis dataKey="stage" />
                          <YAxis />
                          <Tooltip />
                          <Bar dataKey="value" />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Fast Action Queue (Top 200)</CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-sm text-muted-foreground">High risk and not signed — sorted by spend.</div>
                      <div className="mt-3 max-h-[240px] overflow-auto rounded-xl border">
                        <Table>
                          <TableHeader>
                            <TableRow>
                              <TableHead>Supplier</TableHead>
                              <TableHead>Risk</TableHead>
                              <TableHead>Contract</TableHead>
                              <TableHead className="text-right">Spend</TableHead>
                            </TableRow>
                          </TableHeader>
                          <TableBody>
                            {worklist.slice(0, 12).map((s) => (
                              <TableRow key={s.code} className="cursor-pointer" onClick={() => setActiveTab("suppliers")}>
                                <TableCell>
                                  <div className="font-medium">{s.canonicalName}</div>
                                  <div className="text-xs text-muted-foreground">{s.code}</div>
                                </TableCell>
                                <TableCell>
                                  <RiskBadge risk={s.risk} />
                                </TableCell>
                                <TableCell>
                                  <ContractBadge status={s.contractStatus} />
                                </TableCell>
                                <TableCell className="text-right font-medium">{fmtMoney(s.totalSpend)}</TableCell>
                              </TableRow>
                            ))}
                          </TableBody>
                        </Table>
                      </div>
                      <div className="mt-3 flex items-center justify-between">
                        <div className="text-xs text-muted-foreground">Completion (Signed / High risk)</div>
                        <div className="text-sm font-semibold">{(kpis.completion * 100).toFixed(0)}%</div>
                      </div>
                    </CardContent>
                  </Card>
                </div>

                <div className="grid gap-3 md:grid-cols-2">
                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Top risky categories (by suppliers)</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[320px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={topRiskyByCount}
                          layout="vertical"
                          margin={{ left: 60 }}
                          onClick={(state: any) => {
                            const label = state?.activeLabel;
                            if (label) setDrillCategory(label);
                          }}
                        >
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis type="number" />
                          <YAxis dataKey="category" type="category" width={160} />
                          <Tooltip />
                          <Legend />
                          <Bar dataKey="highRiskSuppliers" name="High risk suppliers" onClick={(d: any) => setDrillCategory(d?.payload?.category ?? null)} />
                          <Bar dataKey="suppliers" name="Total suppliers" onClick={(d: any) => setDrillCategory(d?.payload?.category ?? null)} />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Top risky categories (by spend)</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[320px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={topRiskyBySpend}
                          layout="vertical"
                          margin={{ left: 60 }}
                          onClick={(state: any) => {
                            const label = state?.activeLabel;
                            if (label) setDrillCategory(label);
                          }}
                        >
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis type="number" tickFormatter={(v: any) => fmtMoney(Number(v))} />
                          <YAxis dataKey="category" type="category" width={160} />
                          <Tooltip formatter={(v: any) => fmtMoney(Number(v))} />
                          <Legend />
                          <Bar dataKey="highRiskSpend" name="High risk spend" onClick={(d: any) => setDrillCategory(d?.payload?.category ?? null)} />
                          <Bar dataKey="totalSpend" name="Total spend" onClick={(d: any) => setDrillCategory(d?.payload?.category ?? null)} />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>
                </div>

                <div className="grid gap-3 md:grid-cols-3">
                  <Card className="md:col-span-2">
                    <CardHeader>
                      <CardTitle className="text-base">Country split (suppliers)</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[320px]">
                      <div className="mb-2 text-xs text-muted-foreground">Click a country bar to drill down to suppliers.</div>
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={topCountriesByCount}
                          margin={{ left: 10, right: 10 }}
                          onClick={(state: any) => {
                            const label = state?.activeLabel;
                            if (label) setDrillCountry(label);
                          }}
                        >
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis dataKey="country" />
                          <YAxis />
                          <Tooltip />
                          <Legend />
                          <Bar dataKey="highRiskSuppliers" name="High risk" onClick={(d: any) => setDrillCountry(d?.payload?.country ?? null)} />
                          <Bar dataKey="suppliers" name="Total" onClick={(d: any) => setDrillCountry(d?.payload?.country ?? null)} />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Risk mix</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[320px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart data={riskMix}>
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis dataKey="risk" />
                          <YAxis />
                          <Tooltip formatter={(v: any, n: any) => (n === "spend" ? fmtMoney(Number(v)) : v)} />
                          <Legend />
                          <Bar dataKey="suppliers" name="Suppliers" />
                          <Bar dataKey="spend" name="Spend" />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>
                </div>

                <div className="grid gap-3 md:grid-cols-2">
                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Country split (spend)</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[320px]">
                      <div className="mb-2 text-xs text-muted-foreground">Top countries by spend. Click to drill down.</div>
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={topCountriesBySpend}
                          margin={{ left: 10, right: 10 }}
                          onClick={(state: any) => {
                            const label = state?.activeLabel;
                            if (label) setDrillCountry(label);
                          }}
                        >
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis dataKey="country" />
                          <YAxis tickFormatter={(v: any) => fmtMoney(Number(v))} />
                          <Tooltip formatter={(v: any) => fmtMoney(Number(v))} />
                          <Legend />
                          <Bar dataKey="highRiskSpend" name="High risk spend" onClick={(d: any) => setDrillCountry(d?.payload?.country ?? null)} />
                          <Bar dataKey="totalSpend" name="Total spend" onClick={(d: any) => setDrillCountry(d?.payload?.country ?? null)} />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Country risk share</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[320px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={[...countryMetrics]
                            .filter((c) => c.suppliers >= 10)
                            .sort((a, b) => b.riskShare - a.riskShare)
                            .slice(0, 10)}
                          margin={{ left: 10, right: 10 }}
                          onClick={(state: any) => {
                            const label = state?.activeLabel;
                            if (label) setDrillCountry(label);
                          }}
                        >
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis dataKey="country" />
                          <YAxis tickFormatter={(v: any) => `${Math.round(Number(v) * 100)}%`} />
                          <Tooltip formatter={(v: any) => `${Math.round(Number(v) * 100)}%`} />
                          <Bar dataKey="riskShare" name="High risk share" onClick={(d: any) => setDrillCountry(d?.payload?.country ?? null)} />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>
                </div>

                {(drillCategory || drillCountry) ? (
                  <Card>
                    <CardHeader>
                      <CardTitle className="flex items-center justify-between text-base">
                        <span>Drill-down: {drillCategory ? `Category — ${drillCategory}` : `Country — ${drillCountry}`}</span>
                        <Button
                          variant="outline"
                          size="sm"
                          onClick={() => {
                            setDrillCategory(null);
                            setDrillCountry(null);
                          }}
                        >
                          Clear
                        </Button>
                      </CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="text-xs text-muted-foreground">Clicked chart → suppliers table (Top 500 by spend).</div>
                      <div className="mt-3 max-h-[420px] overflow-auto rounded-2xl border">
                        <Table>
                          <TableHeader>
                            <TableRow>
                              <TableHead>Supplier</TableHead>
                              <TableHead>Risk</TableHead>
                              <TableHead>Contract</TableHead>
                              <TableHead className="text-right">PO (slice)</TableHead>
                              <TableHead className="text-right">Spend (slice)</TableHead>
                              <TableHead className="text-right">Overall spend</TableHead>
                              <TableHead>Category</TableHead>
                            </TableRow>
                          </TableHeader>
                          <TableBody>
                            {(drillCategory ? drillSuppliers : drillSuppliersByCountry).map((s) => (
                              <TableRow key={s.code}>
                                <TableCell>
                                  <div className="font-medium">{s.canonicalName}</div>
                                  <div className="text-xs text-muted-foreground">{s.code}</div>
                                </TableCell>
                                <TableCell>
                                  <RiskBadge risk={s.risk} />
                                </TableCell>
                                <TableCell>
                                  <ContractBadge status={s.contractStatus} />
                                </TableCell>
                                <TableCell className="text-right">{Math.round(s.poInSlice)}</TableCell>
                                <TableCell className="text-right font-medium">{fmtMoney(s.spendInSlice)}</TableCell>
                                <TableCell className="text-right text-muted-foreground">{fmtMoney(s.totalSpend)}</TableCell>
                                <TableCell className="min-w-[280px]">
                                  {drillCategory ? (
                                    <Badge variant="outline">{drillCategory}</Badge>
                                  ) : (
                                    <div className="flex flex-wrap gap-1">
                                      {s.categories.slice(0, 2).map((c) => (
                                        <Badge key={c} variant="outline">{c}</Badge>
                                      ))}
                                      {s.categories.length > 2 ? <Badge variant="outline">+{s.categories.length - 2}</Badge> : null}
                                    </div>
                                  )}
                                </TableCell>
                              </TableRow>
                            ))}
                          </TableBody>
                        </Table>
                      </div>
                    </CardContent>
                  </Card>
                ) : null}
              </>
            )}
          </TabsContent>

          <TabsContent value="suppliers" className="mt-4 space-y-4">
            {db.factRows.length === 0 ? (
              <EmptyState title="Import data first" subtitle="Suppliers tab is powered by the Supplier Master derived from your XLSX." />
            ) : (
              <>
                <Card>
                  <CardHeader>
                    <CardTitle className="flex items-center justify-between text-base">
                      <span className="flex items-center gap-2">
                        <Users className="h-4 w-4" /> Supplier Workbench
                      </span>
                      <div className="text-xs text-muted-foreground">Showing up to 1500 rows (performance guardrail)</div>
                    </CardTitle>
                  </CardHeader>
                  <CardContent>
                    <div className="grid gap-2 md:grid-cols-5">
                      <div className="md:col-span-2">
                        <div className="relative">
                          <Search className="absolute left-2 top-2.5 h-4 w-4 text-muted-foreground" />
                          <Input
                            value={q}
                            onChange={(e) => setQ(e.target.value)}
                            placeholder="Search supplier code, name, category, family…"
                            className="pl-8"
                          />
                        </div>
                      </div>

                      <Select value={riskFilter} onValueChange={(v: any) => setRiskFilter(v)}>
                        <SelectTrigger>
                          <SelectValue placeholder="Risk" />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="All">All risks</SelectItem>
                          <SelectItem value="High">High</SelectItem>
                          <SelectItem value="Non-risk">Non-risk</SelectItem>
                          <SelectItem value="Unknown">Unknown</SelectItem>
                        </SelectContent>
                      </Select>

                      <Select value={evalFilter} onValueChange={(v: any) => setEvalFilter(v)}>
                        <SelectTrigger>
                          <SelectValue placeholder="Evaluation" />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="All">All</SelectItem>
                          <SelectItem value="Evaluated">Evaluated</SelectItem>
                          <SelectItem value="Not evaluated">Not evaluated</SelectItem>
                        </SelectContent>
                      </Select>

                      <Select value={categoryFilter} onValueChange={(v: any) => setCategoryFilter(v)}>
                        <SelectTrigger>
                          <SelectValue placeholder="Category" />
                        </SelectTrigger>
                        <SelectContent>
                          {categories.map((c) => (
                            <SelectItem key={c} value={c}>
                              {c}
                            </SelectItem>
                          ))}
                        </SelectContent>
                      </Select>

                      <Select value={contractFilter} onValueChange={(v: any) => setContractFilter(v)}>
                        <SelectTrigger>
                          <SelectValue placeholder="Contract" />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="All">All</SelectItem>
                          <SelectItem value="Not sent">Not sent</SelectItem>
                          <SelectItem value="Sent">Sent</SelectItem>
                          <SelectItem value="Signed">Signed</SelectItem>
                          <SelectItem value="Review">Review</SelectItem>
                          <SelectItem value="Not compliant">Not compliant</SelectItem>
                          <SelectItem value="N/A">N/A</SelectItem>
                        </SelectContent>
                      </Select>
                    </div>

                    <Separator className="my-3" />

                    <div className="max-h-[560px] overflow-auto rounded-2xl border">
                      <Table>
                        <TableHeader>
                          <TableRow>
                            <TableHead>Supplier</TableHead>
                            <TableHead>Risk</TableHead>
                            <TableHead>Evaluated</TableHead>
                            <TableHead>Contract</TableHead>
                            <TableHead>Categories</TableHead>
                            <TableHead className="text-right">Spend</TableHead>
                            <TableHead className="text-right">PO</TableHead>
                            <TableHead>Actions</TableHead>
                          </TableRow>
                        </TableHeader>
                        <TableBody>
                          {supplierFiltered.map((s) => (
                            <TableRow key={s.code}>
                              <TableCell className="min-w-[280px]">
                                <div className="font-medium">{s.canonicalName}</div>
                                <div className="text-xs text-muted-foreground">{s.code}</div>
                                {s.lastTouch ? (
                                  <div className="mt-1 text-[11px] text-muted-foreground">Last touch: {fmtDate(s.lastTouch)}</div>
                                ) : null}
                              </TableCell>
                              <TableCell>
                                <RiskBadge risk={s.risk} />
                              </TableCell>
                              <TableCell>
                                {s.evaluated ? <Badge variant="secondary">Yes</Badge> : <Badge variant="outline">No</Badge>}
                              </TableCell>
                              <TableCell>
                                <ContractBadge status={s.contractStatus} />
                              </TableCell>
                              <TableCell className="min-w-[240px]">
                                <div className="flex flex-wrap gap-1">
                                  {s.categories.slice(0, 3).map((c) => (
                                    <Badge key={c} variant="outline" className="gap-1">
                                      <Tag className="h-3 w-3" /> {c}
                                    </Badge>
                                  ))}
                                  {s.categories.length > 3 ? <Badge variant="outline">+{s.categories.length - 3}</Badge> : null}
                                </div>
                              </TableCell>
                              <TableCell className="text-right font-medium">{fmtMoney(s.totalSpend)}</TableCell>
                              <TableCell className="text-right">{Math.round(s.totalPO)}</TableCell>
                              <TableCell className="min-w-[240px]">
                                <div className="flex flex-wrap gap-2">
                                  <Dialog>
                                    <DialogTrigger asChild>
                                      <Button variant="secondary" size="sm" className="gap-2">
                                        <Settings className="h-4 w-4" /> Open
                                      </Button>
                                    </DialogTrigger>
                                    <DialogContent className="max-w-3xl">
                                      <DialogHeader>
                                        <DialogTitle>Supplier card</DialogTitle>
                                      </DialogHeader>
                                      <div className="grid gap-3 md:grid-cols-2">
                                        <Card>
                                          <CardHeader className="pb-2">
                                            <CardTitle className="text-base">Identity</CardTitle>
                                          </CardHeader>
                                          <CardContent>
                                            <div className="text-sm text-muted-foreground">Supplier code (golden key)</div>
                                            <div className="text-lg font-semibold">{s.code}</div>

                                            <Separator className="my-3" />

                                            <div className="text-sm font-medium">Canonical name</div>
                                            <Input
                                              value={db.overrides[s.code]?.canonicalName ?? s.canonicalName}
                                              onChange={(e) => setSupplierOverride(s.code, { canonicalName: e.target.value })}
                                            />

                                            <div className="mt-3 text-sm font-medium">Name candidates</div>
                                            <div className="mt-2 space-y-2">
                                              {s.nameCandidates.slice(0, 8).map((c) => (
                                                <div key={c.name} className="flex items-center justify-between gap-2 rounded-xl border p-2">
                                                  <div>
                                                    <div className="text-sm font-medium">{c.name}</div>
                                                    <div className="text-xs text-muted-foreground">Seen {c.count}×</div>
                                                  </div>
                                                  <Button variant="outline" size="sm" onClick={() => setCanonical(s.code, c.name)}>
                                                    Use
                                                  </Button>
                                                </div>
                                              ))}
                                            </div>
                                          </CardContent>
                                        </Card>

                                        <Card>
                                          <CardHeader className="pb-2">
                                            <CardTitle className="text-base">Risk & Contract</CardTitle>
                                          </CardHeader>
                                          <CardContent className="space-y-3">
                                            <div className="flex items-center justify-between">
                                              <div>
                                                <div className="text-sm font-medium">Risk</div>
                                                <div className="text-xs text-muted-foreground">Overrides beat data & rules.</div>
                                              </div>
                                              <Select value={db.overrides[s.code]?.risk ?? s.risk} onValueChange={(v: any) => setSupplierOverride(s.code, { risk: v })}>
                                                <SelectTrigger className="w-[160px]">
                                                  <SelectValue />
                                                </SelectTrigger>
                                                <SelectContent>
                                                  <SelectItem value="High">High</SelectItem>
                                                  <SelectItem value="Non-risk">Non-risk</SelectItem>
                                                  <SelectItem value="Unknown">Unknown</SelectItem>
                                                </SelectContent>
                                              </Select>
                                            </div>

                                            <div className="flex items-center justify-between">
                                              <div>
                                                <div className="text-sm font-medium">Contract status</div>
                                                <div className="text-xs text-muted-foreground">Only relevant for High risk.</div>
                                              </div>
                                              <Select
                                                value={db.overrides[s.code]?.contractStatus ?? s.contractStatus}
                                                onValueChange={(v: any) => setSupplierOverride(s.code, { contractStatus: v })}
                                              >
                                                <SelectTrigger className="w-[180px]">
                                                  <SelectValue />
                                                </SelectTrigger>
                                                <SelectContent>
                                                  <SelectItem value="Not sent">Not sent</SelectItem>
                                                  <SelectItem value="Sent">Sent</SelectItem>
                                                  <SelectItem value="Signed">Signed</SelectItem>
                                                  <SelectItem value="Review">Review</SelectItem>
                                                  <SelectItem value="Not compliant">Not compliant</SelectItem>
                                                  <SelectItem value="N/A">N/A</SelectItem>
                                                </SelectContent>
                                              </Select>
                                            </div>

                                            <Separator />

                                            <div className="grid gap-2 md:grid-cols-2">
                                              <div className="rounded-2xl border p-3">
                                                <div className="text-xs text-muted-foreground">Total spend</div>
                                                <div className="text-lg font-semibold">{fmtMoney(s.totalSpend)}</div>
                                              </div>
                                              <div className="rounded-2xl border p-3">
                                                <div className="text-xs text-muted-foreground">Total POs</div>
                                                <div className="text-lg font-semibold">{Math.round(s.totalPO)}</div>
                                              </div>
                                            </div>

                                            <div>
                                              <div className="text-sm font-medium">Notes (override)</div>
                                              <Textarea
                                                value={db.overrides[s.code]?.note ?? ""}
                                                onChange={(e) => setSupplierOverride(s.code, { note: e.target.value })}
                                                placeholder="Decision rationale, next steps, exceptions…"
                                              />
                                            </div>
                                          </CardContent>
                                        </Card>
                                      </div>

                                      <Separator className="my-2" />

                                      <div className="grid gap-3 md:grid-cols-2">
                                        <Card>
                                          <CardHeader className="pb-2">
                                            <CardTitle className="text-base">Category footprint</CardTitle>
                                          </CardHeader>
                                          <CardContent>
                                            <div className="flex flex-wrap gap-1">
                                              {s.categories.map((c) => (
                                                <Badge key={c} variant="outline">
                                                  {c}
                                                </Badge>
                                              ))}
                                            </div>
                                          </CardContent>
                                        </Card>

                                        <Card>
                                          <CardHeader className="pb-2">
                                            <CardTitle className="text-base">Add action to calendar</CardTitle>
                                          </CardHeader>
                                          <CardContent>
                                            <div className="grid gap-2 md:grid-cols-2">
                                              <div>
                                                <div className="text-xs text-muted-foreground">Date</div>
                                                <Input value={taskDate} onChange={(e) => setTaskDate(e.target.value)} type="date" />
                                              </div>
                                              <div>
                                                <div className="text-xs text-muted-foreground">Owner</div>
                                                <Input value={taskOwner} onChange={(e) => setTaskOwner(e.target.value)} />
                                              </div>
                                            </div>
                                            <div className="mt-2">
                                              <div className="text-xs text-muted-foreground">Title</div>
                                              <Input value={taskTitle} onChange={(e) => setTaskTitle(e.target.value)} placeholder="Chase signature / send reminder / review docs…" />
                                            </div>
                                            <div className="mt-2">
                                              <div className="text-xs text-muted-foreground">Note</div>
                                              <Textarea value={taskNote} onChange={(e) => setTaskNote(e.target.value)} />
                                            </div>
                                            <div className="mt-2 flex justify-end">
                                              <Button
                                                className="gap-2"
                                                onClick={() => {
                                                  setTaskSupplierCode(s.code);
                                                  addTask();
                                                }}
                                              >
                                                <CalendarDays className="h-4 w-4" /> Add task
                                              </Button>
                                            </div>
                                          </CardContent>
                                        </Card>
                                      </div>
                                    </DialogContent>
                                  </Dialog>

                                  <Button variant="outline" size="sm" className="gap-2" onClick={() => setSupplierOverride(s.code, { contractStatus: "Sent" })}>
                                    <FileUp className="h-4 w-4" /> Mark Sent
                                  </Button>

                                  <Button variant="outline" size="sm" className="gap-2" onClick={() => setSupplierOverride(s.code, { contractStatus: "Signed" })}>
                                    <CheckCircle2 className="h-4 w-4" /> Mark Signed
                                  </Button>
                                </div>
                              </TableCell>
                            </TableRow>
                          ))}
                        </TableBody>
                      </Table>
                    </div>
                  </CardContent>
                </Card>

                <Card>
                  <CardHeader>
                    <CardTitle className="text-base">Worklist (High risk not signed)</CardTitle>
                  </CardHeader>
                  <CardContent>
                    <div className="max-h-[340px] overflow-auto rounded-2xl border">
                      <Table>
                        <TableHeader>
                          <TableRow>
                            <TableHead>Supplier</TableHead>
                            <TableHead>Contract</TableHead>
                            <TableHead className="text-right">Spend</TableHead>
                            <TableHead>Quick action</TableHead>
                          </TableRow>
                        </TableHeader>
                        <TableBody>
                          {worklist.slice(0, 60).map((s) => (
                            <TableRow key={s.code}>
                              <TableCell>
                                <div className="font-medium">{s.canonicalName}</div>
                                <div className="text-xs text-muted-foreground">{s.code}</div>
                              </TableCell>
                              <TableCell>
                                <ContractBadge status={s.contractStatus} />
                              </TableCell>
                              <TableCell className="text-right font-medium">{fmtMoney(s.totalSpend)}</TableCell>
                              <TableCell>
                                <div className="flex gap-2">
                                  <Button variant="outline" size="sm" onClick={() => setSupplierOverride(s.code, { contractStatus: "Sent" })}>
                                    Sent
                                  </Button>
                                  <Button variant="secondary" size="sm" onClick={() => setSupplierOverride(s.code, { contractStatus: "Signed" })}>
                                    Signed
                                  </Button>
                                  <Button
                                    variant="outline"
                                    size="sm"
                                    onClick={() => {
                                      setTaskSupplierCode(s.code);
                                      setTaskTitle(`Chase signature: ${s.canonicalName}`);
                                      setActiveTab("calendar");
                                    }}
                                  >
                                    Add task
                                  </Button>
                                </div>
                              </TableCell>
                            </TableRow>
                          ))}
                        </TableBody>
                      </Table>
                    </div>
                  </CardContent>
                </Card>
              </>
            )}
          </TabsContent>

          <TabsContent value="categories" className="mt-4 space-y-4">
            {db.factRows.length === 0 ? (
              <EmptyState title="Import data first" subtitle="Category analytics needs supplier master." />
            ) : (
              <>
                <div className="grid gap-3 md:grid-cols-2">
                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">Risky categories (share)</CardTitle>
                    </CardHeader>
                    <CardContent className="h-[360px]">
                      <ResponsiveContainer width="100%" height="100%">
                        <BarChart
                          data={[...categoryMetrics]
                            .filter((c) => c.suppliers >= 15)
                            .sort((a, b) => b.riskShare - a.riskShare)
                            .slice(0, 12)}
                          layout="vertical"
                          margin={{ left: 60 }}
                        >
                          <CartesianGrid strokeDasharray="3 3" />
                          <XAxis type="number" tickFormatter={(v: any) => `${Math.round(Number(v) * 100)}%`} />
                          <YAxis type="category" dataKey="category" width={180} />
                          <Tooltip formatter={(v: any) => `${Math.round(Number(v) * 100)}%`} />
                          <Bar dataKey="riskShare" name="Risk share" />
                        </BarChart>
                      </ResponsiveContainer>
                    </CardContent>
                  </Card>

                  <Card>
                    <CardHeader>
                      <CardTitle className="text-base">All categories (table)</CardTitle>
                    </CardHeader>
                    <CardContent>
                      <div className="max-h-[360px] overflow-auto rounded-2xl border">
                        <Table>
                          <TableHeader>
                            <TableRow>
                              <TableHead>Category</TableHead>
                              <TableHead className="text-right">Suppliers</TableHead>
                              <TableHead className="text-right">High risk</TableHead>
                              <TableHead className="text-right">Risk share</TableHead>
                              <TableHead className="text-right">Spend</TableHead>
                            </TableRow>
                          </TableHeader>
                          <TableBody>
                            {categoryMetrics.map((c) => (
                              <TableRow key={c.category}>
                                <TableCell className="min-w-[240px]">{c.category}</TableCell>
                                <TableCell className="text-right">{c.suppliers}</TableCell>
                                <TableCell className="text-right">{c.highRiskSuppliers}</TableCell>
                                <TableCell className="text-right">{Math.round(c.riskShare * 100)}%</TableCell>
                                <TableCell className="text-right font-medium">{fmtMoney(c.totalSpend)}</TableCell>
                              </TableRow>
                            ))}
                          </TableBody>
                        </Table>
                      </div>
                    </CardContent>
                  </Card>
                </div>

                <Card>
                  <CardHeader>
                    <CardTitle className="flex items-center gap-2 text-base">
                      <Settings className="h-4 w-4" /> Policy layer (Category/Family rules)
                    </CardTitle>
                  </CardHeader>
                  <CardContent>
                    <div className="grid gap-2 md:grid-cols-4">
                      <Select value={newRuleScope} onValueChange={(v: any) => setNewRuleScope(v)}>
                        <SelectTrigger>
                          <SelectValue />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="Category">Category</SelectItem>
                          <SelectItem value="Family">Family</SelectItem>
                        </SelectContent>
                      </Select>

                      <Input value={newRuleKey} onChange={(e) => setNewRuleKey(e.target.value)} placeholder="Exact name (e.g., Transport - Catman)" />

                      <Select value={newRuleRisk} onValueChange={(v: any) => setNewRuleRisk(v)}>
                        <SelectTrigger>
                          <SelectValue />
                        </SelectTrigger>
                        <SelectContent>
                          <SelectItem value="High">High</SelectItem>
                          <SelectItem value="Non-risk">Non-risk</SelectItem>
                          <SelectItem value="Unknown">Unknown</SelectItem>
                        </SelectContent>
                      </Select>

                      <Button className="gap-2" onClick={addRule}>
                        <PlusIcon /> Add rule
                      </Button>
                    </div>

                    <div className="mt-2">
                      <Textarea value={newRuleComment} onChange={(e) => setNewRuleComment(e.target.value)} placeholder="Comment / rationale (optional)" />
                    </div>

                    <Separator className="my-4" />

                    <div className="max-h-[360px] overflow-auto rounded-2xl border">
                      <Table>
                        <TableHeader>
                          <TableRow>
                            <TableHead>Scope</TableHead>
                            <TableHead>Key</TableHead>
                            <TableHead>Default risk</TableHead>
                            <TableHead>Comment</TableHead>
                            <TableHead className="text-right">Action</TableHead>
                          </TableRow>
                        </TableHeader>
                        <TableBody>
                          {db.categoryRules.map((r, idx) => (
                            <TableRow key={`${r.scope}:${r.key}:${idx}`}>
                              <TableCell>
                                <Badge variant="outline">{r.scope}</Badge>
                              </TableCell>
                              <TableCell className="min-w-[260px]">{r.key}</TableCell>
                              <TableCell>
                                <RiskBadge risk={r.defaultRisk} />
                              </TableCell>
                              <TableCell className="text-sm text-muted-foreground">{r.comment ?? ""}</TableCell>
                              <TableCell className="text-right">
                                <Button variant="destructive" size="sm" onClick={() => deleteRule(idx)}>
                                  Delete
                                </Button>
                              </TableCell>
                            </TableRow>
                          ))}
                        </TableBody>
                      </Table>
                    </div>
                  </CardContent>
                </Card>
              </>
            )}
          </TabsContent>

          <TabsContent value="duplicates" className="mt-4 space-y-4">
            {db.factRows.length === 0 ? (
              <EmptyState title="Import data first" subtitle="Duplicate detection relies on supplier master." />
            ) : (
              <Card>
                <CardHeader>
                  <CardTitle className="flex items-center gap-2 text-base">
                    <Split className="h-4 w-4" /> Duplicate Detector
                  </CardTitle>
                </CardHeader>
                <CardContent>
                  <div className="text-sm text-muted-foreground">
                    Duplicates are defined as: <span className="font-medium">same Supplier Code</span> + <span className="font-medium">multiple different names</span>.
                    Recommended canonical is <span className="font-medium">the most frequent name</span>.
                  </div>

                  <Separator className="my-3" />

                  {duplicates.length === 0 ? (
                    <EmptyState title="No duplicates found" subtitle="Your Supplier Dictionary looks clean." />
                  ) : (
                    <div className="space-y-3">
                      {duplicates.map((d) => (
                        <motion.div key={d.code} initial={{ opacity: 0, y: 6 }} animate={{ opacity: 1, y: 0 }}>
                          <Card>
                            <CardContent className="p-4">
                              <div className="flex items-start justify-between gap-3">
                                <div>
                                  <div className="text-sm text-muted-foreground">Supplier code</div>
                                  <div className="text-lg font-semibold">{d.code}</div>
                                </div>
                                <div className="flex items-center gap-2">
                                  <Badge variant="outline">Candidates: {d.candidates.length}</Badge>
                                  <Button variant="secondary" onClick={() => setCanonical(d.code, d.recommended)}>
                                    Use recommended
                                  </Button>
                                </div>
                              </div>

                              <div className="mt-3 grid gap-2 md:grid-cols-2">
                                {d.candidates.map((c) => (
                                  <div key={c.name} className="flex items-center justify-between gap-2 rounded-2xl border p-3">
                                    <div>
                                      <div className="font-medium">{c.name}</div>
                                      <div className="text-xs text-muted-foreground">Seen {c.count}×</div>
                                    </div>
                                    <Button variant="outline" size="sm" onClick={() => setCanonical(d.code, c.name)}>
                                      Select
                                    </Button>
                                  </div>
                                ))}
                              </div>

                              <div className="mt-3 text-xs text-muted-foreground">
                                Current canonical: <span className="font-medium">{d.current}</span> • Recommended: <span className="font-medium">{d.recommended}</span>
                              </div>
                            </CardContent>
                          </Card>
                        </motion.div>
                      ))}
                    </div>
                  )}
                </CardContent>
              </Card>
            )}
          </TabsContent>

          <TabsContent value="bulk" className="mt-4 space-y-4">
            <Card>
              <CardHeader>
                <CardTitle className="flex items-center gap-2 text-base">
                  <FileUp className="h-4 w-4" /> Bulk Operations
                </CardTitle>
              </CardHeader>
              <CardContent className="space-y-4">
                <div className="grid gap-3 md:grid-cols-2">
                  <div>
                    <div className="text-sm font-medium">Supplier codes</div>
                    <div className="text-xs text-muted-foreground">Paste codes separated by newline, comma, semicolon, or space.</div>
                    <Textarea value={bulkCodes} onChange={(e) => setBulkCodes(e.target.value)} placeholder="3302858\n3303076\nA324100_00" className="mt-2 min-h-[160px]" />
                  </div>
                  <div className="space-y-3">
                    <Card>
                      <CardContent className="p-4">
                        <div className="flex items-center justify-between">
                          <div>
                            <div className="text-sm font-medium">Set risk</div>
                            <div className="text-xs text-muted-foreground">Supplier override (wins over data & rules)</div>
                          </div>
                          <Select value={bulkRisk} onValueChange={(v: any) => setBulkRisk(v)}>
                            <SelectTrigger className="w-[160px]">
                              <SelectValue />
                            </SelectTrigger>
                            <SelectContent>
                              <SelectItem value="High">High</SelectItem>
                              <SelectItem value="Non-risk">Non-risk</SelectItem>
                              <SelectItem value="Unknown">Unknown</SelectItem>
                            </SelectContent>
                          </Select>
                        </div>
                        <div className="mt-3 flex justify-end">
                          <Button className="gap-2" onClick={bulkApplyRisk}>
                            <RefreshCw className="h-4 w-4" /> Apply
                          </Button>
                        </div>
                      </CardContent>
                    </Card>

                    <Card>
                      <CardContent className="p-4">
                        <div className="flex items-center justify-between">
                          <div>
                            <div className="text-sm font-medium">Set contract status</div>
                            <div className="text-xs text-muted-foreground">Contract ops tracking</div>
                          </div>
                          <Select value={bulkContract} onValueChange={(v: any) => setBulkContract(v)}>
                            <SelectTrigger className="w-[180px]">
                              <SelectValue />
                            </SelectTrigger>
                            <SelectContent>
                              <SelectItem value="Not sent">Not sent</SelectItem>
                              <SelectItem value="Sent">Sent</SelectItem>
                              <SelectItem value="Signed">Signed</SelectItem>
                              <SelectItem value="Review">Review</SelectItem>
                              <SelectItem value="Not compliant">Not compliant</SelectItem>
                              <SelectItem value="N/A">N/A</SelectItem>
                            </SelectContent>
                          </Select>
                        </div>
                        <div className="mt-3 flex justify-end">
                          <Button className="gap-2" variant="secondary" onClick={bulkApplyContractStatus}>
                            <RefreshCw className="h-4 w-4" /> Apply
                          </Button>
                        </div>
                      </CardContent>
                    </Card>

                    <Card>
                      <CardContent className="p-4">
                        <div>
                          <div className="text-sm font-medium">Set canonical name</div>
                          <div className="text-xs text-muted-foreground">Use this to unify name across the database.</div>
                        </div>
                        <Input value={bulkCanonicalName} onChange={(e) => setBulkCanonicalName(e.target.value)} placeholder="Canonical supplier name" className="mt-2" />
                        <div className="mt-3 flex justify-end">
                          <Button className="gap-2" variant="outline" onClick={bulkApplyCanonicalName}>
                            <RefreshCw className="h-4 w-4" /> Apply
                          </Button>
                        </div>
                      </CardContent>
                    </Card>
                  </div>
                </div>

                <Separator />

                <div className="text-xs text-muted-foreground">
                  Governance tip: use Bulk to mass-set known risk/non-risk suppliers and immediately shrink the evaluation queue.
                </div>
              </CardContent>
            </Card>
          </TabsContent>

          <TabsContent value="log" className="mt-4 space-y-4">
            <Card>
              <CardHeader>
                <CardTitle className="flex items-center gap-2 text-base">
                  <ClipboardList className="h-4 w-4" /> Activity Log (audit trail)
                </CardTitle>
              </CardHeader>
              <CardContent>
                {db.log.length === 0 ? (
                  <EmptyState title="No activity yet" subtitle="Import a file or perform actions to generate an audit trail." />
                ) : (
                  <div className="max-h-[640px] overflow-auto rounded-2xl border">
                    <Table>
                      <TableHeader>
                        <TableRow>
                          <TableHead>When</TableHead>
                          <TableHead>Actor</TableHead>
                          <TableHead>Type</TableHead>
                          <TableHead>Summary</TableHead>
                        </TableRow>
                      </TableHeader>
                      <TableBody>
                        {db.log.slice(0, 800).map((e) => (
                          <TableRow key={e.id}>
                            <TableCell className="whitespace-nowrap">{fmtDate(e.ts)}</TableCell>
                            <TableCell>{e.actor}</TableCell>
                            <TableCell>
                              <Badge variant="outline">{e.type}</Badge>
                            </TableCell>
                            <TableCell className="min-w-[520px]">
                              <div className="font-medium">{e.summary}</div>
                              {e.details ? (
                                <pre className="mt-1 max-w-[780px] overflow-auto rounded-xl bg-muted p-2 text-[11px] text-muted-foreground">
                                  {JSON.stringify(e.details, null, 2)}
                                </pre>
                              ) : null}
                            </TableCell>
                          </TableRow>
                        ))}
                      </TableBody>
                    </Table>
                  </div>
                )}
              </CardContent>
            </Card>
          </TabsContent>

          <TabsContent value="calendar" className="mt-4 space-y-4">
            <div className="grid gap-3 md:grid-cols-2">
              <Card>
                <CardHeader>
                  <CardTitle className="flex items-center gap-2 text-base">
                    <CalendarDays className="h-4 w-4" /> Notes & Action Calendar
                  </CardTitle>
                </CardHeader>
                <CardContent className="space-y-3">
                  <div className="grid gap-2 md:grid-cols-2">
                    <div>
                      <div className="text-xs text-muted-foreground">Date</div>
                      <Input value={taskDate} onChange={(e) => setTaskDate(e.target.value)} type="date" />
                    </div>
                    <div>
                      <div className="text-xs text-muted-foreground">Owner</div>
                      <Input value={taskOwner} onChange={(e) => setTaskOwner(e.target.value)} />
                    </div>
                  </div>
                  <div>
                    <div className="text-xs text-muted-foreground">Supplier code (optional)</div>
                    <Input value={taskSupplierCode} onChange={(e) => setTaskSupplierCode(e.target.value)} placeholder="3302858" />
                  </div>
                  <div>
                    <div className="text-xs text-muted-foreground">Title</div>
                    <Input value={taskTitle} onChange={(e) => setTaskTitle(e.target.value)} placeholder="Send contract / chase signature / review docs…" />
                  </div>
                  <div>
                    <div className="text-xs text-muted-foreground">Note</div>
                    <Textarea value={taskNote} onChange={(e) => setTaskNote(e.target.value)} placeholder="What was done, what is blocked, next step, by whom…" />
                  </div>
                  <div className="flex justify-end">
                    <Button className="gap-2" onClick={addTask}>
                      <PlusIcon /> Add
                    </Button>
                  </div>

                  <Separator />

                  <div className="text-sm font-medium">Tasks on selected day</div>
                  <div className="space-y-2">
                    {(tasksByDate[taskDate] ?? []).length === 0 ? (
                      <div className="text-sm text-muted-foreground">No tasks for {taskDate}</div>
                    ) : (
                      (tasksByDate[taskDate] ?? []).map((t) => (
                        <div key={t.id} className="flex items-start justify-between gap-2 rounded-2xl border p-3">
                          <div>
                            <div className="flex items-center gap-2">
                              {t.status === "done" ? <CheckCircle2 className="h-4 w-4" /> : <AlertCircle className="h-4 w-4" />}
                              <div className="font-medium">{t.title}</div>
                            </div>
                            <div className="mt-1 text-xs text-muted-foreground">Owner: {t.owner}{t.supplierCode ? ` • Supplier: ${t.supplierCode}` : ""}</div>
                            {t.note ? <div className="mt-2 text-sm">{t.note}</div> : null}
                          </div>
                          <div className="flex gap-2">
                            <Button variant="outline" size="sm" onClick={() => toggleTask(t.id)}>
                              {t.status === "done" ? "Undo" : "Done"}
                            </Button>
                            <Button variant="destructive" size="sm" onClick={() => deleteTask(t.id)}>
                              Delete
                            </Button>
                          </div>
                        </div>
                      ))
                    )}
                  </div>
                </CardContent>
              </Card>

              <Card>
                <CardHeader>
                  <CardTitle className="text-base">Month view</CardTitle>
                </CardHeader>
                <CardContent>
                  <div className="grid grid-cols-7 gap-2 text-xs text-muted-foreground">
                    {["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"].map((d) => (
                      <div key={d} className="text-center">{d}</div>
                    ))}
                  </div>
                  <div className="mt-2 grid grid-cols-7 gap-2">
                    {calendarDays.map((c) => {
                      const has = (tasksByDate[c.date] ?? []).length;
                      const isSelected = c.date === taskDate;
                      return (
                        <button
                          key={c.date}
                          onClick={() => setTaskDate(c.date)}
                          className={`rounded-2xl border p-2 text-left transition ${isSelected ? "bg-muted" : "hover:bg-muted/50"}`}
                        >
                          <div className={`text-sm font-medium ${c.inMonth ? "" : "text-muted-foreground"}`}>{c.day}</div>
                          {has ? <div className="mt-1 text-[11px] text-muted-foreground">{has} tasks</div> : <div className="mt-1 text-[11px] text-muted-foreground">&nbsp;</div>}
                        </button>
                      );
                    })}
                  </div>
                </CardContent>
              </Card>
            </div>
          </TabsContent>
        </Tabs>

        <Separator className="my-6" />

        <div className="grid gap-3 md:grid-cols-3">
          <Card className="md:col-span-2">
            <CardHeader>
              <CardTitle className="text-base">Operational guidance baked into the model</CardTitle>
            </CardHeader>
            <CardContent className="space-y-2 text-sm text-muted-foreground">
              <div>
                <span className="font-medium text-foreground">Golden key:</span> Supplier Code. Names are attributes, not identifiers.
              </div>
              <div>
                <span className="font-medium text-foreground">Hierarchy of truth:</span> Supplier overrides → Category/Family rules → Data flags.
              </div>
              <div>
                <span className="font-medium text-foreground">Fast action:</span> Worklist is High risk & not signed, sorted by spend.
              </div>
              <div>
                <span className="font-medium text-foreground">Auditability:</span> Every change writes to Activity Log.
              </div>
            </CardContent>
          </Card>

          <Card>
            <CardHeader>
              <CardTitle className="text-base">System health</CardTitle>
            </CardHeader>
            <CardContent className="space-y-2">
              <div className="flex items-center justify-between">
                <div className="text-sm text-muted-foreground">Rows loaded</div>
                <div className="font-semibold">{db.factRows.length}</div>
              </div>
              <div className="flex items-center justify-between">
                <div className="text-sm text-muted-foreground">Overrides</div>
                <div className="font-semibold">{Object.keys(db.overrides).length}</div>
              </div>
              <div className="flex items-center justify-between">
                <div className="text-sm text-muted-foreground">Rules</div>
                <div className="font-semibold">{db.categoryRules.length}</div>
              </div>
              <div className="flex items-center justify-between">
                <div className="text-sm text-muted-foreground">Tasks</div>
                <div className="font-semibold">{db.tasks.length}</div>
              </div>
              <div className="flex items-center justify-between">
                <div className="text-sm text-muted-foreground">Log entries</div>
                <div className="font-semibold">{db.log.length}</div>
              </div>
            </CardContent>
          </Card>
        </div>
      </div>
    </div>
  );
}

function PlusIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" xmlns="http://www.w3.org/2000/svg">
      <path d="M12 5V19" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
      <path d="M5 12H19" stroke="currentColor" strokeWidth="2" strokeLinecap="round" />
    </svg>
  );
}
