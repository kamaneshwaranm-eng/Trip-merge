import * as XLSX from "xlsx";

export type Row = Record<string, any>;

export const CITIES = [
  "Bengaluru",
  "Mumbai",
  "Trichy",
  "Coimbatore",
  "Nashik",
  "Chennai",
  "Hyderabad",
] as const;

export const MERGE_TYPES = [
  { id: "fnv", label: "FNV Merge", needsBase: true, needsFg: false, needsLoading: false, needsGroups: true, needsBaseKind: true },
  { id: "gro", label: "GRO Merge", needsBase: false, needsFg: true, needsLoading: true, needsGroups: false, needsBaseKind: false },
  { id: "fnv_gro_bread", label: "FNV + GRO Merge (Bread)", needsBase: false, needsFg: true, needsLoading: false, needsGroups: false, needsBaseKind: false },
  { id: "fnv_gro_milk", label: "FNV + GRO Merge (Milk)", needsBase: false, needsFg: true, needsLoading: true, needsGroups: false, needsBaseKind: false },
  
  { id: "gro_bread_milk", label: "GRO Merge (Bread + Milk)", needsBase: true, needsFg: false, needsLoading: false, needsGroups: true, needsBaseKind: true },
  { id: "fnv_gro_cbe_trichy", label: "FNV + GRO Merge (Coimbatore / Trichy)", needsBase: false, needsFg: true, needsLoading: false, needsGroups: false, needsBaseKind: false },
  { id: "fnv_gro_chennai", label: "FNV + GRO Merge (Chennai drops)", needsBase: false, needsFg: true, needsLoading: false, needsGroups: true, needsBaseKind: false },
  { id: "watsapp", label: "WhatsApp Merge", needsBase: true, needsFg: false, needsLoading: false, needsGroups: true, needsBaseKind: true },
] as const;

export type MergeTypeId = (typeof MERGE_TYPES)[number]["id"];

export const CITY_MERGE_TYPES: Record<string, MergeTypeId[]> = {
  Hyderabad: ["fnv"],
  Nashik: ["fnv"],
  Coimbatore: ["fnv", "fnv_gro_cbe_trichy"],
  Trichy: ["fnv", "fnv_gro_cbe_trichy"],
  Chennai: ["fnv", "fnv_gro_chennai"],
  Bengaluru: ["fnv", "gro", "fnv_gro_bread", "fnv_gro_milk", "gro_bread_milk", "watsapp"],
  Mumbai: ["fnv", "gro", "fnv_gro_bread", "fnv_gro_milk", "gro_bread_milk", "watsapp"],
};

export function readWorkbook(file: ArrayBuffer): XLSX.WorkBook {
  return XLSX.read(file, { type: "array" });
}

export function readSheet(wb: XLSX.WorkBook, sheetName: string): Row[] {
  const s = wb.Sheets[sheetName];
  if (!s) return [];
  return XLSX.utils.sheet_to_json(s, { defval: "" });
}

/** Loose string compare */
const norm = (v: any) => String(v ?? "").trim().toLowerCase();

/** Find column key case-insensitively */
function pickCol(row: Row, ...names: string[]): string | undefined {
  const keys = Object.keys(row);
  for (const n of names) {
    const k = keys.find((k) => k.toLowerCase().replace(/[_\s]/g, "") === n.toLowerCase().replace(/[_\s]/g, ""));
    if (k) return k;
  }
  return undefined;
}

interface OutRow {
  SoId: string | number;
  TrmId: string | number;
}

/** For a set of items (customer names OR trip ids), collect SoIds from rows matching filter */
function collectSoIds(rows: Row[], keyCol: string, item: string, extraFilter?: (r: Row) => boolean): { soIds: any[]; trmIds: any[] } {
  const matched = rows.filter((r) => norm(r[keyCol]) === norm(item) && (extraFilter ? extraFilter(r) : true));
  return {
    soIds: matched.map((r) => r[pickCol(r, "SoId", "So Id") || "SoId"]).filter((v) => v !== "" && v != null),
    trmIds: matched.map((r) => r[pickCol(r, "TrmId", "Trmid", "Trm Id") || "TrmId"]).filter((v) => v !== "" && v != null),
  };
}

/**
 * Generic group processor:
 * For each group -> first item's TRMID (single) + every other item's SoIds -> rows.
 * If only 1 item in group, skipped (per spec).
 */
function processGroups(
  rows: Row[],
  keyCol: string,
  groups: string[][],
  trmFilter: (r: Row) => boolean,
  soIdFilter: (r: Row) => boolean,
): OutRow[] {
  const out: OutRow[] = [];
  for (const group of groups) {
    const items = group.filter((x) => x && x.trim());
    if (items.length < 2) continue;
    const firstTrmInfo = collectSoIds(rows, keyCol, items[0], trmFilter);
    const trmId = firstTrmInfo.trmIds[0];
    if (trmId == null) continue;
    for (let i = 1; i < items.length; i++) {
      const info = collectSoIds(rows, keyCol, items[i], soIdFilter);
      for (const s of info.soIds) out.push({ TrmId: trmId, SoId: s });
    }
  }
  return out;
}

/**
 * WhatsApp merge: for a group of items (trip ids or customer names),
 * find the item with the MOST SoIds (rows) matched in the source file —
 * its TrmId becomes the anchor. Every OTHER item's SoIds are mapped to
 * that anchor TrmId. The anchor item's own SoIds are skipped (not output).
 */
function processWatsappGroups(rows: Row[], keyCol: string, groups: string[][]): OutRow[] {
  const out: OutRow[] = [];
  for (const group of groups) {
    const items = group.filter((x) => x && x.trim());
    if (items.length < 2) continue;
    const infos = items.map((it) => collectSoIds(rows, keyCol, it));
    let maxIdx = 0;
    for (let i = 1; i < infos.length; i++) {
      if (infos[i].soIds.length > infos[maxIdx].soIds.length) maxIdx = i;
    }
    const anchorTrm = infos[maxIdx].trmIds[0];
    if (anchorTrm == null) continue;
    for (let i = 0; i < infos.length; i++) {
      if (i === maxIdx) continue; // skip the anchor's own SoIds
      for (const s of infos[i].soIds) out.push({ TrmId: anchorTrm, SoId: s });
    }
  }
  return out;
}

/** Per-store mapping: for each row, TrmId from typeA and SoId from typeB (matched by CustomerName) */
function perStoreMap(fg: Row[], trmFilter: (r: Row) => boolean, soIdFilter: (r: Row) => boolean): OutRow[] {
  const out: OutRow[] = [];
  const byCust = new Map<string, { trms: any[]; sos: any[] }>();
  for (const r of fg) {
    const custKey = pickCol(r, "CustomerName") || "CustomerName";
    const cust = norm(r[custKey]);
    if (!cust) continue;
    if (!byCust.has(cust)) byCust.set(cust, { trms: [], sos: [] });
    const entry = byCust.get(cust)!;
    if (trmFilter(r)) {
      const t = r[pickCol(r, "TrmId") || "TrmId"];
      if (t != null && t !== "") entry.trms.push(t);
    }
    if (soIdFilter(r)) {
      const s = r[pickCol(r, "SoId") || "SoId"];
      if (s != null && s !== "") entry.sos.push(s);
    }
  }
  for (const { trms, sos } of byCust.values()) {
    if (!trms.length || !sos.length) continue;
    const trmId = trms[0];
    for (const s of sos) out.push({ TrmId: trmId, SoId: s });
  }
  return out;
}

// -- Loading sheet parsing (BLR-style) --
// The sheet has repeated triplets (Trip No, Loading Priority, Store Site ID).
// We scan raw cells, find header row containing "Trip No" and "Store Site ID",
// then read rows below. Trip No may be blank for continuation rows.
export function parseLoadingSheet(wb: XLSX.WorkBook): { tripNo: string; store: string }[] {
  const results: { tripNo: string; store: string }[] = [];
  for (const sn of wb.SheetNames) {
    const sheet = wb.Sheets[sn];
    const aoa: any[][] = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
    // Find header row
    let headerRowIdx = -1;
    for (let i = 0; i < aoa.length; i++) {
      const row = aoa[i];
      if (row && row.some((c) => norm(c) === "trip no") && row.some((c) => norm(c) === "store site id")) {
        headerRowIdx = i;
        break;
      }
    }
    if (headerRowIdx === -1) continue;
    const header = aoa[headerRowIdx];
    // Find all column pairs (Trip No idx, Store Site ID idx). We iterate columns and pair each Trip No with the NEXT Store Site ID column after it (before next Trip No).
    const tripIdxs: number[] = [];
    const storeIdxs: number[] = [];
    header.forEach((c, idx) => {
      if (norm(c) === "trip no") tripIdxs.push(idx);
      if (norm(c) === "store site id") storeIdxs.push(idx);
    });
    // pair
    const pairs: [number, number][] = [];
    for (const t of tripIdxs) {
      const s = storeIdxs.find((x) => x > t);
      if (s !== undefined) pairs.push([t, s]);
    }
    // Use only the FIRST pair to avoid duplicate reads (all pivots reflect same base)
    if (!pairs.length) continue;
    const [tCol, sCol] = pairs[0];
    let currentTrip = "";
    for (let r = headerRowIdx + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const t = String(row[tCol] ?? "").trim();
      const store = String(row[sCol] ?? "").trim();
      if (t) currentTrip = t;
      if (store && currentTrip) results.push({ tripNo: currentTrip, store });
    }
  }
  return results;
}

/** Group loading sheet stores by trip number */
export function groupsFromLoading(loading: { tripNo: string; store: string }[]): string[][] {
  const map = new Map<string, string[]>();
  for (const { tripNo, store } of loading) {
    if (!map.has(tripNo)) map.set(tripNo, []);
    map.get(tripNo)!.push(store);
  }
  return [...map.values()];
}

export interface RunInput {
  mergeType: MergeTypeId;
  city: string;
  baseKind?: "TripID" | "CustomerName";
  baseWb?: XLSX.WorkBook | null;
  fgWb?: XLSX.WorkBook | null;
  loadingWb?: XLSX.WorkBook | null;
  groups?: string[][]; // rows of items
}

const typeIs = (r: Row, val: string) => norm(r[pickCol(r, "Type") || "Type"]) === norm(val);
const sotypeIs = (r: Row, val: string) => norm(r[pickCol(r, "sotype_fnv_gro", "sotype") || "sotype_fnv_gro"]) === norm(val);

export function runMerge(input: RunInput): OutRow[] {
  const { mergeType, city, baseKind = "CustomerName" } = input;
  const baseRows = input.baseWb ? readSheet(input.baseWb, city) : [];
  const fgRows = input.fgWb ? readSheet(input.fgWb, city) : [];

  const keyOf = (r: Row) => {
    if (baseKind === "TripID") return pickCol(r, "TripID", "Trip ID", "TripId") || "TripID";
    return pickCol(r, "CustomerName", "Customer Name") || "CustomerName";
  };

  switch (mergeType) {
    case "fnv": {
      if (!baseRows.length || !input.groups) return [];
      const kc = keyOf(baseRows[0]);
      return processGroups(baseRows, kc, input.groups, (r) => sotypeIs(r, "FNV"), (r) => sotypeIs(r, "FNV"));
    }
    case "gro": {
      if (!fgRows.length || !input.loadingWb) return [];
      const loading = parseLoadingSheet(input.loadingWb);
      // Only trips whose Trip No is purely numeric (exclude FNV trips)
      const numericOnly = loading.filter((l) => /^\d+$/.test(String(l.tripNo).trim()));
      const groups = groupsFromLoading(numericOnly);
      const kc = pickCol(fgRows[0], "CustomerName") || "CustomerName";
      return processGroups(fgRows, kc, groups, (r) => typeIs(r, "Milk"), (r) => typeIs(r, "Milk"));
    }
    case "fnv_gro_bread": {
      if (!fgRows.length) return [];
      return perStoreMap(fgRows, (r) => typeIs(r, "FNV"), (r) => typeIs(r, "Bakery_and_Egg"));
    }
    case "fnv_gro_milk": {
      if (!fgRows.length || !input.loadingWb) return [];
      const loading = parseLoadingSheet(input.loadingWb);
      const custKey = pickCol(fgRows[0], "CustomerName") || "CustomerName";
      // Only trips whose Trip No contains "FNV"
      const fnvTrips = new Set(
        loading.filter((l) => /fnv/i.test(String(l.tripNo))).map((l) => l.tripNo),
      );
      const relevantStores = new Set(
        loading.filter((l) => fnvTrips.has(l.tripNo)).map((l) => norm(l.store)),
      );
      const out: OutRow[] = [];
      for (const store of relevantStores) {
        const rowsForStore = fgRows.filter((r) => norm(r[custKey]) === store);
        if (!rowsForStore.length) continue;
        const fnvRow = rowsForStore.find((r) => typeIs(r, "FNV"));
        if (!fnvRow) continue;
        const trm = fnvRow[pickCol(fnvRow, "TrmId") || "TrmId"];
        if (trm == null || trm === "") continue;
        for (const r of rowsForStore) {
          if (typeIs(r, "Milk")) {
            const s = r[pickCol(r, "SoId") || "SoId"];
            if (s != null && s !== "") out.push({ TrmId: trm, SoId: s });
          }
        }
      }
      return out;
    }
    case "gro_bread_milk": {
      if (!baseRows.length || !input.groups) return [];
      const out: OutRow[] = [];
      const kc = keyOf(baseRows[0]);
      const tripKey = pickCol(baseRows[0], "TripID", "Trip ID", "TripId") || "TripID";
      const trmKey = pickCol(baseRows[0], "TrmId", "Trmid", "Trm Id") || "TrmId";
      const soKey = pickCol(baseRows[0], "SoId", "So Id") || "SoId";
      for (const grp of input.groups) {
        const items = grp.filter((x) => x && x.trim());
        if (items.length < 2) continue;
        const rowsInGroup = baseRows.filter((r) => items.some((it) => norm(r[kc]) === norm(it)));
        if (!rowsInGroup.length) continue;
        const tripToSoIds = new Map<string, any[]>();
        const tripToTrm = new Map<string, any>();
        for (const r of rowsInGroup) {
          const tid = String(r[tripKey] ?? "").trim();
          if (!tid) continue;
          if (!tripToSoIds.has(tid)) tripToSoIds.set(tid, []);
          const s = r[soKey];
          if (s != null && s !== "") tripToSoIds.get(tid)!.push(s);
          const t = r[trmKey];
          if (t != null && t !== "" && !tripToTrm.has(tid)) tripToTrm.set(tid, t);
        }
        let anchorTrm: any = null;
        for (const [tid, sos] of tripToSoIds) {
          if (sos.length > 1 && tripToTrm.has(tid)) {
            anchorTrm = tripToTrm.get(tid);
            break;
          }
        }
        if (anchorTrm == null) {
          for (const t of tripToTrm.values()) {
            if (t != null && t !== "") { anchorTrm = t; break; }
          }
        }
        if (anchorTrm == null) continue;
        for (const r of rowsInGroup) {
          const s = r[soKey];
          if (s != null && s !== "") out.push({ TrmId: anchorTrm, SoId: s });
        }
      }
      return out;
    }
    case "fnv_gro_cbe_trichy": {
      if (!fgRows.length) return [];
      return perStoreMap(fgRows, (r) => sotypeIs(r, "FNV"), (r) => sotypeIs(r, "GRO"));
    }
    case "watsapp": {
      if (!baseRows.length || !input.groups) return [];
      const kc = keyOf(baseRows[0]);
      return processWatsappGroups(baseRows, kc, input.groups);
    }
    case "fnv_gro_chennai": {
      if (!fgRows.length || !input.groups) return [];
      const kc = pickCol(fgRows[0], "CustomerName") || "CustomerName";
      return processGroups(fgRows, kc, input.groups, (r) => typeIs(r, "FNV"), (r) => typeIs(r, "Milk") || typeIs(r, "Bakery_and_Egg"));
    }
  }
  return [];
}

export function downloadOutput(rows: OutRow[], filename: string) {
  // Sample format: saleOrderId,trmId,vehicleType,split,updateVehicleType
  const fmt = (v: any) => {
    if (v == null) return "";
    if (typeof v === "number") {
      // Avoid scientific notation for large IDs
      return Number.isInteger(v) ? v.toFixed(0) : String(v);
    }
    return String(v).trim();
  };
  const escape = (v: any) => {
    const s = fmt(v);
    return /[",\n\r]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  };
  const header = "saleOrderId,trmId,vehicleType,split,updateVehicleType";
  const lines = [
    header,
    ...rows.map((r) => `${escape(r.SoId)},${escape(r.TrmId)},,,`),
  ];
  const csv = lines.join("\r\n");
  const name = filename.replace(/\.(xlsx|xls)$/i, ".csv");
  const finalName = /\.csv$/i.test(name) ? name : `${name}.csv`;
  const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = finalName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}



/** Parse textarea input: each line = one group, items separated by comma/tab/whitespace */
export function parseGroupsText(text: string): string[][] {
  return text
    .split(/\r?\n/)
    .map((line) => line.split(/[,\t]+/).map((s) => s.trim()).filter(Boolean))
    .filter((arr) => arr.length > 0);
}

/** Parse groups from uploaded excel: each row = one group, all non-empty cells are items */
export function parseGroupsFromWorkbook(wb: XLSX.WorkBook): string[][] {
  const groups: string[][] = [];
  for (const sn of wb.SheetNames) {
    const aoa: any[][] = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" });
    // If first row looks like headers (D1,D2,Drop 1 etc), skip it
    let start = 0;
    if (aoa.length && aoa[0].every((c) => /^(d\d+|drop\s*\d+|s\d+|store\s*\d+)$/i.test(String(c ?? "").trim()))) {
      start = 1;
    }
    for (let i = start; i < aoa.length; i++) {
      const items = (aoa[i] || []).map((c) => String(c ?? "").trim()).filter(Boolean);
      if (items.length) groups.push(items);
    }
  }
  return groups;
}
