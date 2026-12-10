import {
  TODAY, addMonths, areasOf, consOf, docState, fmt, isHolder, opsOf, partnersOf, qualify, reqsFor, spOf,
  type Alloc, type Data, type PackItem, type QStatus, type RouteStop, type ShipLine, type Shipment, type Species, type V,
} from "./eudr";

/* The 8 EUDR controls: [key, label, automatic] */
export const CTL: [string, string, boolean][] = [
  ["prod", "Productinformatie", true], ["orig", "Herkomst & geolocatie", true], ["defor", "Ontbossing", false], ["degr", "Bosdegradatie", false],
  ["legal", "Legaliteit", false], ["sc", "Supply chain", true], ["doc", "Documentatie", true], ["trace", "Traceerbaarheid", true],
];
export const MODES = ["Zee", "Weg", "Spoor", "Lucht"];
export type SStatus = "Concept" | "Onvolledig" | "Geblokkeerd" | "Gereed" | "Vrijgegeven";
export type STab = "alg" | "lines" | "route" | "docs" | "ctl";
export interface SIssue { m: string; tab: STab; sub: string; c?: string; block?: boolean; pk?: boolean; dds?: boolean }

/* DDS (due diligence statement) as returned by TRACES */
export const DDS_ST: [string, string][] = [["Ingediend", "Ingediend"], ["Beschikbaar", "Beschikbaar"], ["Afgewezen", "Afgewezen"], ["Ingetrokken", "Ingetrokken"]];
export const DDS_OK = ["Ingediend", "Beschikbaar"];
/** Why the DDS of a shipment is not (yet) valid for release; "" when it is. */
export function ddsGap(sh: Shipment): string {
  const miss = ([[sh.ddsRef, "referentienummer"], [sh.ddsVer, "verificatienummer"], [sh.ddsOn, "datum ingediend"], [sh.ddsSt, "status"]] as const).filter(([v]) => !v).map(([, l]) => l);
  if (miss.length === 4) return "DDS-gegevens uit TRACES nog niet vastgelegd";
  if (miss.length) return "DDS onvolledig: " + miss.join(", ") + " ontbreekt";
  if (!DDS_OK.includes(sh.ddsSt ?? "")) return `DDS heeft status ${sh.ddsSt} in TRACES: dien een nieuwe DDS in`;
  return "";
}
export function valDds(v: V): string | undefined {
  const ref = (v.ddsRef ?? "").trim().toUpperCase(), ver = (v.ddsVer ?? "").trim().toUpperCase();
  if (!ref) return "Referentienummer is verplicht.";
  if (!/^[A-Z0-9-]{8,30}$/.test(ref)) return "Referentienummer bestaat uit 8 tot 30 letters/cijfers (zoals in TRACES).";
  if (!ver) return "Verificatienummer is verplicht.";
  if (!/^[A-Z0-9]{6,20}$/.test(ver)) return "Verificatienummer bestaat uit 6 tot 20 letters/cijfers (zoals in TRACES).";
  if (!v.ddsOn) return "Datum ingediend is verplicht.";
  if (v.ddsOn > TODAY) return "Datum ingediend kan niet in de toekomst liggen.";
  if (!DDS_ST.some(([k]) => k === v.ddsSt)) return "Kies de status in TRACES.";
  if ((v.ddsNote ?? "").length > 500) return "Opmerking is maximaal 500 tekens.";
}

export const r3 = (n: number) => Math.round((Number(n) || 0) * 1000) / 1000;
export const fmtN = (n: number) => (Number(n) || 0).toLocaleString("nl-NL", { maximumFractionDigits: 3 });
export const num = (s: string) => Number(String(s ?? "").replace(",", "."));

export const linesOf = (d: Data, id: string) => d.shipLines.filter((l) => l.ship === id);
export const allocsOf = (d: Data, lid: string) => d.allocs.filter((a) => a.line === lid);
export const routeOf = (d: Data, id: string) => d.routes.filter((r) => r.ship === id).sort((a, b) => a.seq - b.seq);
export const relOf = (d: Data, id: string) => d.releases.find((r) => r.ship === id && r.current);
export const packOf = (d: Data, id: string) => { const ps = d.packs.filter((p) => p.ship === id); return ps[ps.length - 1] ?? null; };
export const shipVol = (d: Data, id: string) => r3(linesOf(d, id).reduce((t, l) => t + (Number(l.vol) || 0), 0));
export const allocSum = (d: Data, lid: string) => r3(allocsOf(d, lid).reduce((t, a) => t + a.vol, 0));

export function areaCtx(d: Data, aid: string) {
  const a = d.areas.find((x) => x.id === aid); if (!a) return null;
  const o = d.ops.find((x) => x.id === a.op); if (!o) return null;
  const c = d.concessions.find((x) => x.id === o.con); if (!c) return null;
  const p = d.partners.find((x) => x.id === c.holder) ?? null;
  return { a, o, c, p };
}
/** All kapvakken of a supplier (optionally only those that contain a species). */
export function supAreas(d: Data, sid: string, sp?: string) {
  const out: NonNullable<ReturnType<typeof areaCtx>>[] = [];
  partnersOf(d, sid).filter((p) => isHolder(d, p)).forEach((p) => consOf(d, p.id).forEach((c) => opsOf(d, c.id).forEach((o) => areasOf(d, o.id).forEach((a) => {
    if (!sp || spOf(d, a.id).some((x) => x.sp === sp)) out.push({ a, o, c, p });
  }))));
  return out;
}
export function supSpecies(d: Data, sid: string): Species[] {
  const s = new Set<string>();
  supAreas(d, sid).forEach((x) => spOf(d, x.a.id).forEach((y) => s.add(y.sp)));
  return d.species.filter((w) => w.active && s.has(w.id));
}

/** Approved documents along the chain of a shipment: these go into the evidence pack. */
export function chainDocs(d: Data, id: string): PackItem[] {
  const sh = d.shipments.find((x) => x.id === id); if (!sh) return [];
  const out: PackItem[] = [];
  const add = (scope: Parameters<typeof reqsFor>[1], ent: string, country: string, role: string, label: string) =>
    reqsFor(d, scope, country, role).filter((r) => r.mand).forEach((r) => {
      const st = docState(d, r, ent);
      if (st.k === "OK" && st.doc) out.push({ doc: st.doc.id, label, req: r.name, file: st.doc.file, validTo: st.doc.validTo || "" });
    });
  const s = d.suppliers.find((x) => x.id === sh.sup);
  if (s) add("Leverancier", s.id, s.country, "", s.name);
  routeOf(d, id).forEach((rt) => { const p = d.partners.find((x) => x.id === rt.partner); if (p) add("Ketenpartner", p.id, p.country, p.role, p.name); });
  const cs = new Set<string>(), as = new Set<string>();
  linesOf(d, id).forEach((l) => allocsOf(d, l.id).forEach((al) => { const x = areaCtx(d, al.area); if (x) { as.add(x.a.id); cs.add(x.c.id); } }));
  cs.forEach((cid) => { const c = d.concessions.find((x) => x.id === cid)!; add("Concessie", c.id, c.country, "", "Concessie " + c.no); });
  as.forEach((aid) => { const x = areaCtx(d, aid)!; add("Kapvak", aid, x.c.country, "", "Kapvak " + x.a.code); });
  add("Zending", sh.id, sh.country, "", "Zending " + sh.id);
  return out;
}

export interface ShipResult {
  I: SIssue[]; st: SStatus; auto: Record<string, "OK" | "Issue">; cd: PackItem[];
  pk: ReturnType<typeof packOf>; fresh: boolean; rel: ReturnType<typeof relOf>; pre: number; qst: QStatus | null; qTo: string;
}

/** All open points of a shipment, following the mockup rules. */
export function shipCheck(d: Data, id: string): ShipResult {
  const sh = d.shipments.find((x) => x.id === id)!;
  const I: SIssue[] = [];
  const add = (m: string, tab: STab, o: Partial<SIssue> = {}) => I.push({ m, tab, sub: "", ...o });
  const F: [keyof Shipment, string][] = [["sup", "Leverancier"], ["country", "Land van herkomst"], ["ref", "Referentie"], ["etd", "Vertrekdatum"], ["eta", "Aankomstdatum"], ["pol", "Haven van laden"], ["pod", "Haven van aankomst"], ["mode", "Transportwijze"]];
  const miss = F.filter(([k]) => !sh[k]).map(([, l]) => l);
  if (miss.length) add("Ontbrekend: " + miss.join(", "), "alg");
  if (sh.etd && sh.eta && sh.eta <= sh.etd) add("Aankomstdatum moet na de vertrekdatum liggen", "alg");
  const s = d.suppliers.find((x) => x.id === sh.sup);
  const qs = s ? qualify(d, s.id) : null;
  if (s && qs) {
    if (qs.st !== "Goedgekeurd") add(`Leverancier ${s.name} is niet goedgekeurd (status: ${qs.st})`, "alg", { c: "sc", sub: "Leverancierskwalificatie" });
    else if (sh.etd && qs.q && qs.q.to < sh.etd) add(`Goedkeuring van de leverancier verloopt vóór de vertrekdatum (${fmt(qs.q.to)})`, "alg", { c: "sc", sub: "Leverancierskwalificatie" });
  }
  const ls = linesOf(d, id);
  if (!ls.length) add("Nog geen zendingregels", "lines", { c: "prod" });
  const usedCons = new Set<string>();
  ls.forEach((l) => {
    const w = d.species.find((x) => x.id === l.sp);
    const lbl = `${w ? w.trade : l.sp} · ${fmtN(l.vol)} m³`;
    if (!w || !w.active) add("Houtsoort is niet (meer) actief", "lines", { c: "prod", sub: lbl });
    if (!(l.vol > 0)) add("Volume moet groter zijn dan 0", "lines", { c: "prod", sub: lbl });
    const al = allocsOf(d, l.id), sum = allocSum(d, l.id);
    if (sum < r3(l.vol)) add(`Nog ${fmtN(r3(l.vol - sum))} m³ niet toegewezen aan een kapvak`, "lines", { c: "trace", sub: lbl });
    if (sum > r3(l.vol)) add(`Er is ${fmtN(r3(sum - l.vol))} m³ te veel toegewezen`, "lines", { c: "trace", sub: lbl });
    al.forEach((a) => {
      const x = areaCtx(d, a.area);
      if (!x) { add("Toegewezen kapvak bestaat niet meer", "lines", { c: "orig", sub: lbl }); return; }
      const l2 = `${lbl} → kapvak ${x.a.code}`;
      usedCons.add(x.c.id);
      if (!x.p || x.p.sup !== sh.sup) add("Kapvak hoort niet bij deze leverancier", "lines", { c: "orig", sub: l2 });
      if (!spOf(d, x.a.id).some((y) => y.sp === l.sp)) add("Houtsoort komt niet voor in dit kapvak", "lines", { c: "orig", sub: l2 });
      if (sh.etd && (x.o.from > sh.etd || x.o.to < sh.etd)) add(`Operationeel jaar ${x.o.year} is niet geldig op de vertrekdatum`, "lines", { c: "orig", sub: l2 });
      if (qs?.issues.some((i) => i.node === "a:" + x.a.id || i.node === "c:" + x.c.id || i.node === "o:" + x.o.id)) add("Kapvak of concessie heeft open punten in het leveranciersdossier", "lines", { c: "orig", sub: l2 });
    });
  });
  const rt = routeOf(d, id);
  if (!rt.length) add("Nog geen route vastgelegd", "route", { c: "sc" });
  rt.forEach((r) => {
    const p = d.partners.find((x) => x.id === r.partner);
    if (!p) { add("Routepartner bestaat niet meer", "route", { c: "sc" }); return; }
    if (p.sup !== sh.sup) add("Partner hoort niet bij deze leverancier", "route", { c: "sc", sub: p.name });
    const n = partnerOpen(d, qs, p.id);
    if (n) add(`Partner heeft ${n} open punt(en) in het leveranciersdossier`, "route", { c: "sc", sub: p.name });
    const rl = d.roles.find((x) => x.id === p.role);
    const rps = rt.map((x) => d.partners.find((y) => y.id === x.partner)).filter((x): x is NonNullable<typeof x> => !!x);
    const hasPrev = rps.some((q) => q.id !== p.id && (p.prev === q.id || q.next === p.id));
    const hasNext = rps.some((q) => q.id !== p.id && (p.next === q.id || q.prev === p.id));
    if (!hasPrev && !rl?.noPrev) add("Voorgaande ketenpartner ontbreekt in de route", "route", { c: "sc", sub: p.name });
    if (!hasNext && !rl?.noNext) add("Opvolgende ketenpartner ontbreekt in de route", "route", { c: "sc", sub: p.name });
  });
  usedCons.forEach((cid) => {
    const c = d.concessions.find((x) => x.id === cid);
    if (c && !rt.some((r) => r.partner === c.holder)) {
      const h = d.partners.find((x) => x.id === c.holder);
      add(`Concessiehouder ${h?.name ?? ""} ontbreekt in de route`, "route", { c: "trace", sub: "Concessie " + c.no });
    }
  });
  reqsFor(d, "Zending", sh.country, "").filter((r) => r.mand).forEach((r) => {
    const st = docState(d, r, sh.id);
    if (st.k !== "OK") add(`${r.name}: ${st.k.toLowerCase()}`, "docs", { c: "doc" });
  });
  CTL.filter((c) => !c[2]).forEach(([k, l]) => {
    const x = d.controls.find((y) => y.ship === id && y.type === k);
    if (!x) add(`Controle ${l} nog niet beoordeeld`, "ctl");
    else if (x.result === "Issue") add(`Controle ${l}: Issue`, "ctl", { block: true, sub: x.note });
  });
  d.risks.filter((r) => r.ship === id && r.status === "Open").forEach((r) => add("Open risico-issue: " + r.title, "ctl", { block: true, sub: r.id }));
  const auto: Record<string, "OK" | "Issue"> = {};
  CTL.filter((c) => c[2]).forEach(([k]) => { auto[k] = I.some((i) => i.c === k) ? "Issue" : "OK"; });
  const cd = chainDocs(d, id), key = cd.map((x) => x.doc).sort().join("|");
  const pk = packOf(d, id);
  const fresh = !!pk && pk.items.map((x) => x.doc).sort().join("|") === key;
  const pre = I.length;
  const dg = ddsGap(sh);
  if (dg) add(dg, "ctl", { dds: true });
  if (!pre) {
    if (!pk) add("Evidence pack nog niet bevroren", "ctl", { pk: true });
    else if (!fresh) add("Evidence pack is verouderd: opnieuw bevriezen", "ctl", { pk: true });
  }
  const rel = relOf(d, id);
  const concept = !ls.length && !rt.length;
  let st: SStatus;
  if (rel) st = "Vrijgegeven";
  else if (I.some((i) => i.block)) st = "Geblokkeerd";
  else if (I.some((i) => !i.pk)) st = concept ? "Concept" : "Onvolledig";
  else st = "Gereed";
  return { I, st, auto, cd, pk, fresh, rel, pre, qst: qs?.st ?? null, qTo: qs?.q?.to ?? "" };
}

/** Open points in the supplier dossier that concern a partner (its own node and its sources). */
export function partnerOpen(d: Data, qs: ReturnType<typeof qualify> | null, pid: string) {
  if (!qs) return 0;
  const nodes = new Set<string>(["p:" + pid]);
  consOf(d, pid).forEach((c) => { nodes.add("c:" + c.id); opsOf(d, c.id).forEach((o) => { nodes.add("o:" + o.id); areasOf(d, o.id).forEach((a) => nodes.add("a:" + a.id)); }); });
  return qs.issues.filter((i) => nodes.has(i.node)).length;
}

/* ---------- validators (from the mockup) ---------- */
export function valShip(d: Data, v: V, sh: Shipment | null): string | undefined {
  if (!v.sup) return "Kies een leverancier.";
  if (!d.suppliers.some((s) => s.id === v.sup)) return "Onbekende leverancier.";
  if (sh && v.sup !== sh.sup && (linesOf(d, sh.id).length || routeOf(d, sh.id).length)) return "Leverancier kan niet wijzigen: er zijn al regels of routepartners.";
  if (!v.ref || v.ref.length < 3) return "Referentie is verplicht (minimaal 3 tekens).";
  if (v.ref.length > 50) return "Referentie is maximaal 50 tekens.";
  if (d.shipments.some((x) => x.id !== sh?.id && x.sup === v.sup && x.ref.toLowerCase() === v.ref.toLowerCase())) return "Deze referentie bestaat al voor deze leverancier.";
  if (v.etd && v.eta && v.eta <= v.etd) return "Aankomstdatum moet na de vertrekdatum liggen.";
  if (v.etd && v.etd < addMonths(TODAY, -12)) return "Vertrekdatum ligt meer dan 12 maanden in het verleden.";
  if (v.etd && v.etd > addMonths(TODAY, 24)) return "Vertrekdatum ligt meer dan 24 maanden in de toekomst.";
  if (!MODES.includes(v.mode)) return "Kies een transportwijze.";
  if ((v.pol ?? "").length > 60 || (v.pod ?? "").length > 60 || (v.vessel ?? "").length > 60) return "Havens en schip/vervoerder zijn maximaal 60 tekens.";
}
export function valLine(d: Data, v: V, shipId: string, l: ShipLine | null): string | undefined {
  const n = num(v.vol);
  if (!v.sp) return "Kies een houtsoort.";
  if (!(n > 0)) return "Volume moet groter zijn dan 0.";
  if (n > 100000) return "Volume is onrealistisch groot (max. 100.000 m³).";
  if (linesOf(d, shipId).some((x) => x.id !== l?.id && x.sp === v.sp)) return "Deze houtsoort staat al op de zending. Pas de bestaande regel aan.";
  if (l) {
    const sum = allocSum(d, l.id);
    if (v.sp !== l.sp && allocsOf(d, l.id).length) return "Houtsoort kan niet wijzigen zolang er toewijzingen zijn.";
    if (r3(n) < sum) return `Volume is kleiner dan al toegewezen (${fmtN(sum)} m³). Verwijder eerst toewijzingen.`;
  }
}

/* re-number a route after a change */
export const renumber = (rs: RouteStop[], ship: string) => {
  const mine = rs.filter((r) => r.ship === ship).sort((a, b) => a.seq - b.seq).map((r, i) => ({ ...r, seq: i + 1 }));
  return [...rs.filter((r) => r.ship !== ship), ...mine];
};
export type { Alloc };
