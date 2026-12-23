import fs from "node:fs";
import path from "node:path";
import XLSX from "xlsx";

const ROOT = path.resolve(process.cwd());
const DATA_DIR = path.join(ROOT, "data");
const OUT_DIR = path.join(ROOT, "web", "data");
fs.mkdirSync(DATA_DIR, { recursive: true });
fs.mkdirSync(OUT_DIR, { recursive: true });

const REGISTRY_MAP = {
  VCS: "Verra",
  GOLD: "Gold Standard",
  GS: "Gold Standard",
  ACR: "ACR",
  CAR: "CAR",
  ART: "ART TREES",
  ISO: "Isometric",
};

function cleanStr(v) {
  if (v === null || v === undefined) return "";
  return String(v).replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}

function num(v) {
  if (typeof v === "number" && Number.isFinite(v)) return v;
  const n = Number(String(v || "").replace(/,/g, "").trim());
  return Number.isFinite(n) ? n : 0;
}

function normRegistry(raw) {
  const s = cleanStr(raw);
  const up = s.toUpperCase();
  if (REGISTRY_MAP[up]) return REGISTRY_MAP[up];
  if (up.includes("VERRA") || up.includes("VCS")) return "Verra";
  if (up.includes("GOLD")) return "Gold Standard";
  if (up.includes("ISOMETRIC")) return "Isometric";
  if (up.includes("ART")) return "ART TREES";
  if (up.includes("ACR") || up.includes("AMBITIOUS") || up.includes("AMERICAN")) return "ACR";
  if (up.includes("CAR") || up.includes("CLIMATE ACTION")) return "CAR";
  return s || "Other";
}

function excelDateToIso(v) {
  if (!v) return "";
  if (typeof v === "number" && v > 20000 && v < 80000) {
    const d = new Date(Math.round((v - 25569) * 86400 * 1000));
    return Number.isNaN(d.getTime()) ? "" : d.toISOString().slice(0, 10);
  }
  const s = cleanStr(v);
  const parsed = Date.parse(s);
  if (!Number.isNaN(parsed)) return new Date(parsed).toISOString().slice(0, 10);
  return s.slice(0, 10);
}

async function resolveLatestVrodUrl() {
  const pageUrl = "https://gspp.berkeley.edu/berkeley-carbon-trading-project/offsets-database";
  const res = await fetch(pageUrl);
  if (!res.ok) throw new Error(`Failed to fetch Berkeley page: HTTP ${res.status}`);
  const html = await res.text();
  const matches = [...html.matchAll(/href=["']([^"']*Voluntary-Registry-Offsets-Database--v(\d{4})-(\d{2})[^"']*\.xlsx)["']/gi)];
  if (!matches.length) throw new Error("No VROD xlsx link found on Berkeley page");
  matches.sort((a, b) => `${b[2]}-${b[3]}`.localeCompare(`${a[2]}-${a[3]}`));
  const rel = matches[0][1];
  const fullUrl = rel.startsWith("http") ? rel : `https://gspp.berkeley.edu${rel}`;
  const version = `v${matches[0][2]}-${matches[0][3]}`;
  return { fullUrl, version };
}

async function ensureXlsx() {
  const localPath = path.join(DATA_DIR, "vrod-latest.xlsx");
  const versionFile = path.join(DATA_DIR, "vrod-version.txt");

  if (process.env.FORCE_DOWNLOAD === "1" || !fs.existsSync(localPath)) {
    const { fullUrl, version } = await resolveLatestVrodUrl();
    console.log(`Downloading ${version} from ${fullUrl} ...`);
    const res = await fetch(fullUrl);
    if (!res.ok) throw new Error(`Download failed: HTTP ${res.status}`);
    const buf = Buffer.from(await res.arrayBuffer());
    fs.writeFileSync(localPath, buf);
    fs.writeFileSync(versionFile, `${version}\n${fullUrl}\n`);
    return { localPath, version, sourceUrl: fullUrl };
  }

  let version = "v2026-10";
  let sourceUrl = "https://gspp.berkeley.edu/assets/uploads/page/Voluntary-Registry-Offsets-Database--v2026-10.xlsx";
  if (fs.existsSync(versionFile)) {
    const lines = fs.readFileSync(versionFile, "utf8").trim().split(/\r?\n/);
    if (lines[0]) version = lines[0];
    if (lines[1]) sourceUrl = lines[1];
  } else {
    try {
      const latest = await resolveLatestVrodUrl();
      version = latest.version;
      sourceUrl = latest.fullUrl;
    } catch {
      // keep fallback
    }
  }
  return { localPath, version, sourceUrl };
}

async function fetchWorldBankEmissions() {
  // EN.GHG.CO2.MT.CE.AR5 = Total CO2 emissions (Mt CO2e, AR5) - pre-baked to avoid browser CORS errors
  const map = {};
  try {
    const res = await fetch("https://api.worldbank.org/v2/country/all/indicator/EN.GHG.CO2.MT.CE.AR5?format=json&per_page=1000&mrnev=1");
    if (!res.ok) return map;
    const json = await res.json();
    const rows = Array.isArray(json) && Array.isArray(json[1]) ? json[1] : [];
    for (const r of rows) {
      if (r?.country?.value && r.value !== null && Number.isFinite(r.value)) {
        map[cleanStr(r.country.value)] = { mt: Math.round(r.value * 100) / 100, year: String(r.date || "") };
      }
    }
  } catch (err) {
    console.warn("World Bank fetch skipped:", err.message);
  }
  return map;
}

const { localPath, version, sourceUrl } = await ensureXlsx();
console.log(`Reading ${localPath} (${version}) ...`);
const wb = XLSX.readFile(localPath, { sheets: ["PROJECTS"] });
const sheet = wb.Sheets["PROJECTS"];
const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true });
const headers = rows[3] || [];

// Locate key column indices dynamically where possible
const findCol = (rx, fallback) => {
  const idx = headers.findIndex((h) => rx.test(cleanStr(h)));
  return idx >= 0 ? idx : fallback;
};

const COL = {
  id: 0,
  name: 1,
  registry: 2,
  arb: 3,
  status: 4,
  scope: 5,
  type: 6,
  rr: 7,
  methodology: 8,
  region: 10,
  country: 11,
  state: 12,
  developer: 14,
  issued: 15,
  retired: 16,
  remaining: 17,
  buffer: 18,
  revCovered: 19,
  revUncovered: 20,
  bufferReleased: 21,
  firstVintage: 22,
  verifier: findCol(/^Verifier$/i, 119),
  estAnnual: findCol(/Estimated Annual/i, 120),
  registered: findCol(/Project Registered/i, 128),
  certs: findCol(/^Certifications$/i, 129),
  docs: findCol(/Registry Documents/i, 131),
  website: findCol(/Project Website/i, 132),
};

// Vintage year columns: 23..53 (issued by vintage), 54..84 (retired in year), 133..163 (issued by issuance year)
const YEARS = [];
for (let c = 23; c <= 53; c++) {
  const y = num(headers[c]);
  if (y >= 1996 && y <= 2030) YEARS.push(y);
}
const ISS_YEARS = [];
for (let c = 133; c <= 163; c++) {
  const y = num(headers[c]);
  if (y >= 1996 && y <= 2030) ISS_YEARS.push(y);
}

const wbEmissions = await fetchWorldBankEmissions();

// Dictionary compression for strings to keep projects.json compact & blazing fast
const dicts = { reg: [], status: [], scope: [], type: [], rr: [], region: [], country: [], dev: [], ver: [], meth: [] };
const dMaps = {};
for (const k of Object.keys(dicts)) dMaps[k] = new Map();
function intern(k, val) {
  const s = cleanStr(val) || "Unknown";
  if (dMaps[k].has(s)) return dMaps[k].get(s);
  const idx = dicts[k].length;
  dicts[k].push(s);
  dMaps[k].set(s, idx);
  return idx;
}

const projects = [];
const regAgg = new Map();
const countryAgg = new Map();
const scopeAgg = new Map();
const typeAgg = new Map();
const devAgg = new Map();
const verAgg = new Map();

const annualIssuedVintage = {};
const annualRetired = {};
const annualIssuedYear = {};
for (const y of YEARS) {
  annualIssuedVintage[y] = 0;
  annualRetired[y] = 0;
}
for (const y of ISS_YEARS) {
  annualIssuedYear[y] = 0;
}

let totIssued = 0;
let totRetired = 0;
let totRemaining = 0;
let totBuffer = 0;
let corsiaCount = 0;
let sdgCount = 0;
let arbCount = 0;
let removalIssued = 0;
let reductionIssued = 0;

function bumpAgg(map, key, issued, retired, remaining, isRemoval, regName, extra = {}) {
  let o = map.get(key);
  if (!o) {
    o = { name: key, projects: 0, issued: 0, retired: 0, remaining: 0, removal: 0, byReg: {}, byYear: {}, ...extra };
    map.set(key, o);
  }
  o.projects++;
  o.issued += issued;
  o.retired += retired;
  o.remaining += remaining;
  if (isRemoval) o.removal += issued;
  if (regName) o.byReg[regName] = (o.byReg[regName] || 0) + issued;
  return o;
}

for (let i = 4; i < rows.length; i++) {
  const r = rows[i];
  if (!r || !r[COL.id]) continue;

  const id = cleanStr(r[COL.id]);
  const name = cleanStr(r[COL.name]);
  const reg = normRegistry(r[COL.registry]);
  const status = cleanStr(r[COL.status]) || "Unknown";
  const scope = cleanStr(r[COL.scope]) || "Other";
  const type = cleanStr(r[COL.type]) || "Other";
  const rrRaw = cleanStr(r[COL.rr]);
  const rr = /remov/i.test(rrRaw) && /reduc/i.test(rrRaw) ? "Mixed" : /remov/i.test(rrRaw) ? "Removal" : "Reduction";
  const isRemoval = rr === "Removal";
  const region = cleanStr(r[COL.region]) || "Other";
  const country = cleanStr(r[COL.country]) || "International";
  const dev = cleanStr(r[COL.developer]) || "Not disclosed";
  const ver = cleanStr(r[COL.verifier]) || "Not listed";
  const meth = cleanStr(r[COL.methodology]) || "Not listed";
  const certs = cleanStr(r[COL.certs]);
  const arb = /^yes|compliance|early/i.test(cleanStr(r[COL.arb])) ? 1 : 0;
  const corsia = /corsia/i.test(certs) ? 1 : 0;
  const sdg = /sdg|sustainable development/i.test(certs) ? 1 : 0;
  const docs = cleanStr(r[COL.docs]);
  const url = /^https?:\/\//i.test(docs) ? docs : "";
  const regDate = excelDateToIso(r[COL.registered]);
  const firstVintage = num(r[COL.firstVintage]) || 0;

  const issued = Math.max(0, Math.round(num(r[COL.issued])));
  const retired = Math.max(0, Math.round(num(r[COL.retired])));
  const remaining = Math.max(0, Math.round(num(r[COL.remaining])));
  const buffer = Math.max(0, Math.round(num(r[COL.buffer])));
  const revCov = Math.max(0, Math.round(num(r[COL.revCovered])));
  const revUncov = Math.max(0, Math.round(num(r[COL.revUncovered])));

  totIssued += issued;
  totRetired += retired;
  totRemaining += remaining;
  totBuffer += buffer;
  if (corsia) corsiaCount++;
  if (sdg) sdgCount++;
  if (arb) arbCount++;
  if (isRemoval) removalIssued += issued;
  else reductionIssued += issued;

  const rObj = bumpAgg(regAgg, reg, issued, retired, remaining, isRemoval, null);
  const cObj = bumpAgg(countryAgg, country, issued, retired, remaining, isRemoval, reg, {
    region,
    emissionsMt: wbEmissions[country]?.mt ?? null,
    emissionsYear: wbEmissions[country]?.year ?? null,
  });
  bumpAgg(scopeAgg, scope, issued, retired, remaining, isRemoval, reg);
  bumpAgg(typeAgg, type, issued, retired, remaining, isRemoval, reg, { scope });
  if (dev && dev !== "Not disclosed") bumpAgg(devAgg, dev, issued, retired, remaining, isRemoval, reg);
  if (ver && ver !== "Not listed") bumpAgg(verAgg, ver, issued, retired, remaining, isRemoval, reg);

  // Vintage arrays (compact: only non-zero pairs [year, issued]!)
  const vintages = [];
  for (let idx = 0; idx < YEARS.length; idx++) {
    const y = YEARS[idx];
    const vi = Math.round(num(r[23 + idx]));
    const vr = Math.round(num(r[54 + idx]));
    if (vi > 0) {
      annualIssuedVintage[y] += vi;
      rObj.byYear[y] = (rObj.byYear[y] || 0) + vi;
      cObj.byYear[y] = (cObj.byYear[y] || 0) + vi;
      vintages.push([y, vi, vr > 0 ? vr : 0]);
    }
    if (vr > 0) annualRetired[y] += vr;
  }
  for (let idx = 0; idx < ISS_YEARS.length; idx++) {
    const y = ISS_YEARS[idx];
    const yi = Math.round(num(r[133 + idx]));
    if (yi > 0) annualIssuedYear[y] += yi;
  }

  // Flags bitmask: 1=arb, 2=corsia, 4=sdg
  const flags = (arb ? 1 : 0) | (corsia ? 2 : 0) | (sdg ? 4 : 0);

  // Compact project tuple:
  // [id, name, regIdx, statusIdx, scopeIdx, typeIdx, rrIdx, regionIdx, countryIdx, devIdx, verIdx, methIdx,
  //  issued, retired, remaining, buffer, revCov, revUncov, firstVintage, flags, regDate, url, vintages]
  projects.push([
    id,
    name,
    intern("reg", reg),
    intern("status", status),
    intern("scope", scope),
    intern("type", type),
    intern("rr", rr),
    intern("region", region),
    intern("country", country),
    intern("dev", dev),
    intern("ver", ver),
    intern("meth", meth),
    issued,
    retired,
    remaining,
    buffer,
    revCov,
    revUncov,
    firstVintage,
    flags,
    regDate,
    url,
    vintages,
  ]);
}

// Sort by issued descending
projects.sort((a, b) => b[12] - a[12]);

const finalize = (map, limit = 9999) =>
  [...map.values()]
    .sort((a, b) => b.issued - a.issued)
    .slice(0, limit);

const meta = {
  version,
  sourceUrl,
  generatedAt: new Date().toISOString(),
  totals: {
    projects: projects.length,
    issued: totIssued,
    retired: totRetired,
    remaining: totRemaining,
    retirementRate: totIssued ? Math.round((totRetired / totIssued) * 1000) / 10 : 0,
    bufferPool: totBuffer,
    countries: countryAgg.size,
    registries: regAgg.size,
    scopes: scopeAgg.size,
    types: typeAgg.size,
    corsiaProjects: corsiaCount,
    sdgProjects: sdgCount,
    arbProjects: arbCount,
    removalIssued,
    reductionIssued,
  },
  years: YEARS,
  annual: {
    issuedByVintage: YEARS.map((y) => annualIssuedVintage[y] || 0),
    retiredByYear: YEARS.map((y) => annualRetired[y] || 0),
    issuedByIssuanceYear: ISS_YEARS.map((y) => annualIssuedYear[y] || 0),
    issuanceYears: ISS_YEARS,
  },
  dicts,
};

const leaderboards = {
  registries: finalize(regAgg),
  countries: finalize(countryAgg, 200),
  scopes: finalize(scopeAgg),
  types: finalize(typeAgg, 100),
  developers: finalize(devAgg, 100),
  verifiers: finalize(verAgg, 100),
};

fs.writeFileSync(path.join(OUT_DIR, "meta.json"), JSON.stringify(meta));
fs.writeFileSync(path.join(OUT_DIR, "leaderboards.json"), JSON.stringify(leaderboards));
fs.writeFileSync(path.join(OUT_DIR, "projects.json"), JSON.stringify(projects));

const sizes = ["meta.json", "leaderboards.json", "projects.json"].map((f) => {
  const bytes = fs.statSync(path.join(OUT_DIR, f)).size;
  return `${f}: ${(bytes / 1024 / 1024).toFixed(2)} MB`;
});
console.log("BUILD COMPLETE:", version);
console.log("Totals:", JSON.stringify(meta.totals));
console.log("Registries:", leaderboards.registries.map((r) => `${r.name}=${r.projects}`).join(", "));
console.log("Sizes:", sizes.join(" | "));
