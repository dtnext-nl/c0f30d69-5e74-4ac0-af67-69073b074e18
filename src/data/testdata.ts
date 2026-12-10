/* Demo/test data: 20 suppliers with sources and 15 shipments in fixed end states.
   Every test record carries the Testdata flag (IsTestData); removal only touches flagged records. */
import {
  TEST_COLLS, TODAY, iso, masterUsed, qualify, reqsFor, type MasterKey,
  type Area, type AreaSpecies, type Concession, type Data, type Doc, type OpYear, type Partner, type Qual, type Scope, type Supplier,
} from "./eudr";
import { CTL, chainDocs, shipCheck } from "./ship";

const day = (n: number) => { const x = new Date(TODAY + "T00:00:00"); x.setDate(x.getDate() + n); return iso(x); };
const plus = (d: string, n: number) => { const x = new Date(d + "T00:00:00"); x.setDate(x.getDate() + n); return iso(x); };
const pad = (n: number, l = 3) => String(n).padStart(l, "0");

/* name, country, city, contact, region */
const SUPS: [string, string, string, string, string][] = [
  ["Bois du Littoral SARL", "CM", "Douala", "Jean-Paul Mbarga", "Littoral"],
  ["Forestière de la Sangha SA", "CG", "Ouesso", "Aimé Moukoko", "Sangha"],
  ["Ogooué Timber SA", "GA", "Libreville", "Claire Ndong", "Ogooué-Ivindo"],
  ["Cameroun Hardwood Export", "CM", "Douala", "Samuel Eto Nkoulou", "Est"],
  ["Société Forestière du Dja", "CM", "Yaoundé", "Marie Abena", "Dja-et-Lobo"],
  ["Gabon Bois Durables", "GA", "Owendo", "Patrick Mba Obame", "Ngounié"],
  ["Likouala Wood Industries", "CG", "Pointe-Noire", "Didier Okemba", "Likouala"],
  ["Scierie de Kribi SARL", "CM", "Kribi", "Hélène Ngo Biyong", "Sud"],
  ["Nyanga Forest Products", "GA", "Tchibanga", "Rodrigue Mouele", "Nyanga"],
  ["Mayombe Export SA", "CG", "Pointe-Noire", "Fabrice Loemba", "Kouilou"],
  ["Boumba Timber SARL", "CM", "Yokadouma", "Alain Mvondo", "Boumba-et-Ngoko"],
  ["Ivindo Hardwoods SA", "GA", "Makokou", "Sylvie Nzé", "Ogooué-Ivindo"],
  ["Niari Bois Tropicaux", "CG", "Dolisie", "Christian Mabiala", "Niari"],
  ["Ebolowa Forestry SARL", "CM", "Ebolowa", "Rose Ella Mengue", "Sud"],
  ["Moyen-Ogooué Lumber", "GA", "Lambaréné", "Thierry Ondo", "Moyen-Ogooué"],
  ["Lobéké Sawmills SA", "CM", "Douala", "Paul Ateba", "Est"],
  ["Plateaux Timber Congo", "CG", "Brazzaville", "Grâce Mbemba", "Plateaux"],
  ["Woleu-Ntem Bois SA", "GA", "Oyem", "Jules Ekomie", "Woleu-Ntem"],
  ["Mbam Forest Company", "CM", "Bafia", "Esther Ndzana", "Centre"],
  ["Cuvette Wood Trading", "CG", "Owando", "Serge Ibara", "Cuvette"],
];
const PORT: Record<string, string> = { CM: "Douala", GA: "Owendo", CG: "Pointe-Noire" };
const VESSELS = ["MSC Adriana", "CMA CGM Kribi", "Maersk Lomé", "Grimaldi Grande Africa", "Safmarine Ngami", "MSC Sasha"];
const MID = ["Zagerij", "Scierie"];

/* Status plan per supplier index */
type SupPlan = "ok" | "inc-doc" | "inc-rej" | "inc-profile" | "inc-chain" | "inc-source" | "ready" | "expired";
const PLAN: SupPlan[] = [
  "ok", "ok", "ok", "ok", "ok", "ok", "ok", "ok", "ok", "ok",
  "inc-doc", "inc-rej", "inc-profile", "inc-chain", "inc-source",
  "ready", "ready",
  "expired", "expired", "expired",
];
/* Shipment plan: [supplier index, kind] */
type ShipPlan = "released" | "ready" | "inc-alloc" | "inc-docs" | "blk-defor" | "blk-risk" | "blk-legal";
const SHIPS: [number, ShipPlan][] = [
  [0, "released"], [1, "released"], [2, "released"], [3, "released"], [4, "released"],
  [5, "ready"], [6, "ready"], [7, "ready"], [8, "ready"], [9, "ready"],
  [0, "inc-alloc"], [3, "inc-docs"],
  [1, "blk-defor"], [6, "blk-risk"], [8, "blk-legal"],
];

export interface TestSummary { suppliers: number; shipments: number; records: number }
type Flag = { id: string; test?: boolean };
const flagged = (xs: Flag[]) => xs.filter((x) => x.test === true);

/** Records carrying the Testdata flag. */
export function testSummary(d: Data): TestSummary {
  const records = TEST_COLLS.reduce((t, c) => t + flagged(d[c]).length, 0);
  return { suppliers: flagged(d.suppliers).length, shipments: flagged(d.shipments).length, records };
}

/** Removes only the records that carry the Testdata flag. Flagged master data that is still used by
    remaining (non-test) records is kept, so real data never loses a country, species, role or requirement. */
export function removeTestData(d: Data): Data {
  const out = { ...d } as Record<string, unknown>;
  TEST_COLLS.forEach((c) => { out[c] = (d[c] as Flag[]).filter((x) => x.test !== true); });
  const r = out as unknown as Data;
  const MASTER: MasterKey[] = ["reqs", "roles", "species", "countries"];
  MASTER.forEach((k) => {
    const back = (d[k] as Flag[]).filter((x) => x.test === true && (masterUsed(r, k, x.id) || (k === "species" && r.shipLines.some((l) => l.sp === x.id))));
    if (back.length) (out as Record<string, Flag[]>)[k] = [...(r[k] as Flag[]), ...back];
  });
  return r;
}

/** Flagged master records that stay because real data uses them. */
export function keptMaster(d: Data): number {
  const r = removeTestData(d);
  return (["countries", "species", "roles", "reqs"] as const).reduce((t, k) => t + flagged(r[k]).length, 0);
}

export interface TestResult { data: Data; sup: Record<string, number>; ship: Record<string, number> }

/** Adds the full demo set. Throws a readable message when master data is missing. */
export function buildTestData(d0: Data): TestResult {
  const d = structuredClone(d0);
  const before = Object.fromEntries(TEST_COLLS.map((c) => [c, new Set((d[c] as Flag[]).map((x) => x.id))]));
  /* every run gets its own batch number so test data can be added again and again */
  let b = 1;
  while (TEST_COLLS.some((c) => (d[c] as Flag[]).some((x) => x.id.includes(`-T${b}-`)))) b++;
  const T = (p: string) => `${p}-T${b}-`;
  const tag = b > 1 ? ` (${b})` : "";
  /* ---------- master data: everything the set needs, created (with the Testdata flag) when missing ---------- */
  const COUNTRY_NAMES: Record<string, string> = { CM: "Kameroen", GA: "Gabon", CG: "Congo" };
  Object.entries(COUNTRY_NAMES).forEach(([id, name]) => { if (!d.countries.some((c) => c.id === id)) d.countries.push({ id, name, active: true }); });
  let nRol = 0, nSpc = 0, nReq = 0;
  const role = (name: string, holder: boolean, noPrev: boolean, noNext: boolean) => {
    nRol++;
    const r = { id: T("ROL") + pad(nRol, 2), name, holder, noPrev, noNext, active: true };
    d.roles.push(r);
    return r;
  };
  const act = d.roles.filter((r) => r.active);
  const holder = act.find((r) => r.holder && r.noPrev && !r.noNext) ?? act.find((r) => r.holder && !r.noNext) ?? role("Concessiehouder" + tag, true, true, false);
  const last = act.find((r) => r.noNext && !r.holder && !r.noPrev) ?? role("Exporteur" + tag, false, false, true);
  const mid = act.find((r) => !r.holder && !r.noNext && !r.noPrev && /zag|scie|verwerk/i.test(r.name)) ?? act.find((r) => !r.holder && !r.noNext && !r.noPrev) ?? role("Zagerij" + tag, false, false, false);
  const SP: [string, string][] = [["Azobé", "Lophira alata"], ["Sapelli", "Entandrophragma cylindricum"], ["Iroko", "Milicia excelsa"]];
  SP.forEach(([trade, sci]) => {
    if (d.species.filter((x) => x.active).length >= 2 || d.species.some((x) => x.active && x.trade.toLowerCase() === trade.toLowerCase())) return;
    nSpc++;
    d.species.push({ id: T("SPC") + pad(nSpc, 2), trade, sci, cn: "4407.29", active: true });
  });
  const species = d.species.filter((s) => s.active);
  const req = (name: string, scope: Scope, valReq: boolean) => {
    nReq++;
    d.reqs.push({ id: T("REQ") + pad(nReq, 2), name: name + tag, scope, country: "", role: "", mand: true, valReq, types: ["PDF"], active: true });
  };
  const mandFor = (scope: Scope) => d.reqs.filter((r) => r.active && r.mand && r.scope === scope && !r.country && !r.role).length;
  if (!mandFor("Leverancier")) req("Supplier Declaration", "Leverancier", true);
  const zMissing = 2 - mandFor("Zending");
  if (zMissing > 0) ["Commercial Invoice", "Bill of Lading"].slice(0, zMissing).forEach((n) => req(n, "Zending", false));

  const users = d.users.filter((u) => u.active).map((u) => u.name);
  const uPrep = users[0] ?? "Inkoper Hout", uRev = users[1] ?? users[0] ?? "Kwaliteitsfunctionaris", uAppr = users[2] ?? users[1] ?? "Directie";
  const year = Number(TODAY.slice(0, 4));

  let nDoc = 0, nPrt = 0, nCon = 0, nOps = 0, nKap = 0, nLas = 0;
  const ext = (types: string[]) => ({ PDF: ".pdf", JPG: ".jpg", PNG: ".png", GeoJSON: ".geojson" } as Record<string, string>)[types[0] ?? "PDF"] ?? ".pdf";
  const addDocs = (scope: Scope, ent: string, country: string, role: string, label: string, validTo = day(365)) =>
    reqsFor(d, scope, country, role).filter((r) => r.mand).forEach((r) => {
      nDoc++;
      const doc: Doc = {
        id: T("DOC") + pad(nDoc, 4), req: r.id, ent, file: `${r.name} - ${label}${ext(r.types)}`.replace(/[\\/:*?"<>|]/g, "-"),
        no: `${r.id.replace("REQ-", "")}-${year}-${pad(nDoc, 4)}`, validTo: r.valReq ? validTo : "", status: "Goedgekeurd", by: uRev, reason: "", fileId: "",
      };
      d.docs.push(doc);
    });

  /* ---------- suppliers ---------- */
  const supIds: string[] = [];
  const holdersOf: Record<string, Partner[]> = {};
  PLAN.forEach((plan, i) => {
    const [name0, country, city, contact, region] = SUPS[i];
    const name = name0 + tag;
    const id = T("SUP") + pad(i + 1, 2);
    supIds.push(id);
    const mail = name.toLowerCase().replace(/[^a-z]+/g, "").slice(0, 14) + ".example";
    const s: Supplier = {
      id, name, country, reg: `RC/${country}/${2010 + (i % 12)}/B/${pad(1000 + i * 37, 4)}`, tax: `M0${pad(51000 + i * 113, 6)}`, address: `BP ${120 + i * 7}`, city,
      contact, email: `info@${mail}`, phone: `+${country === "CM" ? 237 : country === "GA" ? 241 : 242} 6${pad(10000000 + i * 1234567, 8).slice(0, 8)}`, comp: `compliance@${mail}`,
      prod: [country], isProducer: "Nee", ownsConc: "Nee", processes: "Ja", chainKnown: "Ja", geo: "Ja",
    };
    d.suppliers.push(s);
    addDocs("Leverancier", id, country, "", name);

    /* chain: holder(s) -> processor -> exporter; two parallel holders for a few suppliers */
    const nH = i === 0 || i === 3 || i === 15 ? 2 : 1;
    const ps: Partner[] = [];
    const mk = (pname: string, role: string, no: number): Partner => {
      nPrt++;
      return { id: T("PRT") + pad(nPrt), sup: id, name: pname, role, country, reg: `RC/${country}/${2005 + (nPrt % 15)}/A/${pad(nPrt * 53, 4)}`, no: String(no), prev: "", next: "" };
    };
    const base = name0.replace(/\s+(SARL|SA)$/, "");
    const hs = Array.from({ length: nH }, (_, k) => mk(`${base} Concession ${k ? "Nord" : region}`, holder.id, k + 1));
    const m = mid ? mk(`${MID[i % 2]} ${city}`, mid.id, nH + 1) : null;
    const ex = mk(`${base} Export`, last.id, nH + (m ? 2 : 1));
    hs.forEach((h) => { h.next = (m ?? ex).id; });
    if (m) { m.prev = hs[0].id; m.next = ex.id; ex.prev = m.id; } else ex.prev = hs[0].id;
    ps.push(...hs, ...(m ? [m] : []), ex);
    d.partners.push(...ps);
    holdersOf[id] = hs;
    ps.forEach((p) => addDocs("Ketenpartner", p.id, p.country, p.role, p.name));

    /* sources: concession -> operational year -> 2 cutting areas with 2 species each */
    hs.forEach((h, k) => {
      nCon++;
      const c: Concession = { id: T("CON") + pad(nCon), holder: h.id, no: `${country === "CM" ? "UFA" : "CFAD"} ${pad(10 + i, 2)}-${pad(100 + nCon, 3)}`, country, region, ha: 40000 + nCon * 2750, from: day(-900 - k * 30), to: day(1500) };
      d.concessions.push(c);
      addDocs("Concessie", c.id, country, "", "Concessie " + c.no);
      nOps++;
      const o: OpYear = { id: T("OPS") + pad(nOps), con: c.id, year, pao: `PAO-${year}-${pad(nOps, 3)}`, from: day(-200), to: day(200) };
      d.ops.push(o);
      for (let a = 0; a < 2; a++) {
        nKap++;
        const ar: Area = { id: T("KAP") + pad(nKap), op: o.id, code: `AAC ${year}-${pad(nKap, 3)}`, aac: `AAC/${country}/${year}/${pad(nKap, 4)}`, ha: 1800 + ((nKap * 137) % 900) };
        d.areas.push(ar);
        for (let z = 0; z < Math.min(2, species.length); z++) {
          nLas++;
          const x: AreaSpecies = { id: T("LAS") + pad(nLas), area: ar.id, sp: species[(nKap + z) % species.length].id, vol: 800 + ((nLas * 211) % 1600) };
          d.areaSpecies.push(x);
        }
        addDocs("Kapvak", ar.id, country, "", "Kapvak " + ar.code);
      }
    });

    /* approval and deliberate gaps */
    const qual = (on: string, to: string, note: string): Qual => ({ id: T("QUA") + pad(i + 1, 2), sup: id, prep: uPrep, appr: uAppr, on, to, current: true, note });
    if (plan === "ok") d.quals.push(qual(day(-45 - i * 3), day(320 - i * 3), "Volledig dossier, vier-ogen beoordeeld."));
    if (plan === "expired") d.quals.push(qual(day(-400 - i * 5), day(-20 - (i - 17) * 25), "Goedkeuring verlopen; herkwalificatie nodig."));
    if (plan === "inc-doc") d.docs = d.docs.filter((x) => !(x.ent === id && d.reqs.find((r) => r.id === x.req)?.scope === "Leverancier"));
    if (plan === "inc-rej") {
      const doc = d.docs.find((x) => ps.some((p) => p.id === x.ent)) ?? d.docs.find((x) => x.ent === id);
      if (doc) Object.assign(doc, { status: "Afgekeurd", reason: "Document onleesbaar en niet ondertekend; opnieuw aanleveren." });
    }
    if (plan === "inc-profile") Object.assign(s, { contact: "", email: "", geo: "", chainKnown: "" });
    if (plan === "inc-chain") {
      const p = m ?? hs[0];
      p.reg = ""; p.next = "";
      if (m) ex.prev = "";
    }
    if (plan === "inc-source") {
      const c = d.concessions.find((x) => x.holder === hs[0].id);
      if (c) c.to = day(-15);
      const a = d.areas.find((x) => d.ops.some((o) => o.id === x.op && o.con === c?.id));
      if (a) { a.aac = ""; d.areaSpecies = d.areaSpecies.filter((x) => x.area !== a.id); }
    }
  });

  /* ---------- shipments ---------- */
  let nLine = 0, nAl = 0, nRt = 0, nCtl = 0, nRsk = 0, nPk = 0, nRel = 0;
  SHIPS.forEach(([si, kind], j) => {
    const sid = supIds[si], s = d.suppliers.find((x) => x.id === sid)!;
    const id = T("SHP") + pad(j + 1, 2);
    const etd = kind === "released" ? day(-12 - j * 7) : kind === "ready" ? day(4 + (j - 5) * 5) : day(14 + j);
    const sh = { id, sup: sid, ref: `${s.name.slice(0, 3).toUpperCase()}-${year}-${pad(410 + j * 17, 4)}`, country: s.country, etd, eta: plus(etd, 24),
      pol: PORT[s.country] ?? "Douala", pod: j % 3 ? "Rotterdam" : "Antwerpen", mode: "Zee", vessel: VESSELS[j % VESSELS.length] };
    d.shipments.push(sh);
    /* lines from the first holder's areas */
    const h = holdersOf[sid][0];
    const con = d.concessions.find((c) => c.holder === h.id)!;
    const op = d.ops.find((o) => o.con === con.id)!;
    const ars = d.areas.filter((a) => a.op === op.id);
    ars.forEach((a, k) => {
      const sp = d.areaSpecies.find((x) => x.area === a.id);
      if (!sp) return;
      nLine++;
      const vol = 35 + ((j * 13 + k * 29) % 60) + 0.5 * k;
      d.shipLines.push({ id: T("SHL") + pad(nLine), ship: id, sp: sp.sp, vol });
      nAl++;
      d.allocs.push({ id: T("ALC") + pad(nAl), line: T("SHL") + pad(nLine), area: a.id, vol: kind === "inc-alloc" && k === 1 ? vol - 12.5 : vol });
    });
    /* route: the whole chain of the supplier */
    d.partners.filter((p) => p.sup === sid).sort((a, b) => Number(a.no) - Number(b.no)).forEach((p, k) => {
      nRt++;
      d.routes.push({ id: T("RTE") + pad(nRt), ship: id, partner: p.id, seq: k + 1 });
    });
    /* shipment documents */
    addDocs("Zending", id, s.country, "", "Zending " + id, day(150));
    if (kind === "inc-docs") {
      const z = d.docs.filter((x) => x.ent === id);
      if (z.length) d.docs = d.docs.filter((x) => x.id !== z[Math.min(1, z.length - 1)].id);
    }
    /* manual controls */
    const on = kind === "released" ? day(-14 - j * 7) : day(-1 - (j % 4));
    CTL.filter((c) => !c[2]).forEach(([k]) => {
      if (kind === "inc-docs" && k === "legal") return;
      const issue = (kind === "blk-defor" && k === "defor") || (kind === "blk-legal" && k === "legal");
      nCtl++;
      d.controls.push({ id: T("CTL") + pad(nCtl), ship: id, type: k, result: issue ? "Issue" : "OK", by: uRev, on,
        note: issue ? (k === "defor" ? "Satellietbeelden tonen recente kap buiten het kapvak; nadere toelichting leverancier vereist." : "Kapvergunning niet sluitend met het operationeel jaar.") : "Geen bijzonderheden; beoordeeld op basis van satellietbeelden, vergunningen en ketendocumenten." });
    });
    if (kind === "blk-risk" || kind === "blk-legal") {
      nRsk++;
      d.risks.push({ id: T("RSK") + pad(nRsk, 2), ship: id, title: kind === "blk-risk" ? "Mogelijke vermenging met hout van onbekende herkomst" : "Twijfel over geldigheid kapvergunning",
        ctl: kind === "blk-risk" ? "trace" : "legal", desc: "Bevinding tijdens de due-diligencebeoordeling; aanvullend bewijs opgevraagd bij de leverancier.",
        status: "Open", by: uRev, on, measure: "", closeNote: "", closedBy: "", closedOn: "" });
    }
  });

  /* evidence packs and releases once all records exist */
  SHIPS.forEach(([, kind], j) => {
    if (kind !== "released" && kind !== "ready") return;
    const id = T("SHP") + pad(j + 1, 2);
    nPk++;
    const pk = { id: T("EVP") + pad(nPk, 2), ship: id, on: kind === "released" ? day(-13 - j * 7) : TODAY, by: uRev, items: chainDocs(d, id) };
    d.packs.push(pk);
    const sh = d.shipments.find((x) => x.id === id)!;
    const sub = kind === "released" ? day(-13 - j * 7) : day(-1);
    Object.assign(sh, { ddsRef: `${String(year).slice(-2)}NL${pad(j + 1, 2)}T${String(b).padStart(2, "0")}DDS${pad(731 + j * 37, 4)}`.toUpperCase(), ddsVer: `VRF${pad(5821 + j * 113, 4)}${"KLMNPQRSTX"[j % 10]}`,
      ddsOn: sub, ddsSt: kind === "released" ? "Beschikbaar" : "Ingediend", ddsNote: "", ddsBy: uRev, ddsAt: sub });
    if (kind === "released") {
      nRel++;
      d.releases.push({ id: T("REL") + pad(nRel, 2), ship: id, prep: uPrep, appr: uAppr, on: day(-13 - j * 7), current: true, pack: pk.id, note: "Alle controles OK; vrijgegeven voor import." });
    }
  });

  /* stamp every new record with the Testdata flag */
  TEST_COLLS.forEach((c) => (d[c] as Flag[]).forEach((x) => { if (!before[c].has(x.id)) x.test = true; }));

  const count = (xs: string[]) => xs.reduce<Record<string, number>>((m, k) => ({ ...m, [k]: (m[k] ?? 0) + 1 }), {});
  return {
    data: d,
    sup: count(supIds.map((id) => qualify(d, id).st)),
    ship: count(SHIPS.map((_, j) => shipCheck(d, T("SHP") + pad(j + 1, 2)).st)),
  };
}
