/* ============ types ============ */
export type YN = "" | "Ja" | "Nee";
export type Scope = "Leverancier" | "Ketenpartner" | "Concessie" | "Kapvak" | "Zending";
export interface Country { test?: boolean; id: string; name: string; active: boolean }
export interface Species { test?: boolean; id: string; trade: string; sci: string; cn: string; active: boolean }
export interface ChainRole { test?: boolean; id: string; name: string; holder: boolean; noPrev: boolean; noNext: boolean; active: boolean }
export interface Req { test?: boolean; id: string; name: string; scope: Scope; country: string; role: string; mand: boolean; valReq: boolean; types: string[]; active: boolean }
export interface Supplier { test?: boolean;
  id: string; name: string; country: string; reg: string; tax: string; address: string; city: string;
  contact: string; email: string; phone: string; comp: string; prod: string[];
  isProducer: YN; ownsConc: YN; processes: YN; chainKnown: YN; geo: YN;
}
export interface Partner { test?: boolean; id: string; sup: string; name: string; role: string; country: string; reg: string; no: string; prev: string; next: string }
export interface Concession { test?: boolean; id: string; holder: string; no: string; country: string; region: string; ha: number | null; from: string; to: string }
export interface OpYear { test?: boolean; id: string; con: string; year: number; pao: string; from: string; to: string }
export interface Area { test?: boolean; id: string; op: string; code: string; aac: string; ha: number | null }
export interface AreaSpecies { test?: boolean; id: string; area: string; sp: string; vol: number }
export type DocStatus = "Geüpload" | "Goedgekeurd" | "Afgekeurd";
export interface Doc { test?: boolean; id: string; req: string; ent: string; file: string; no: string; validTo: string; status: DocStatus; by: string; reason: string; fileId: string }
export interface Qual { test?: boolean; id: string; sup: string; prep: string; appr: string; on: string; to: string; current: boolean; note: string }
export interface URole { id: string; name: string; desc: string; perms: Perm[]; active: boolean }
export interface User { id: string; name: string; email: string; role: string; active: boolean }

export const PERM_GROUPS: [string, [Perm, string][]][] = [
  ["Leveranciers", [["sup.create", "Leverancier aanmaken"], ["sup.edit", "Leverancier wijzigen"]]],
  ["Supply chain & bronnen", [["chain.manage", "Ketenpartners beheren"], ["src.manage", "Bronnen beheren (concessie, jaar, kapvak, houtsoort)"]]],
  ["Documenten", [["doc.upload", "Documenten uploaden"], ["doc.review", "Documenten beoordelen (goed-/afkeuren)"]]],
  ["Kwalificatie", [["qual.prepare", "Kwalificatie voorbereiden"], ["qual.approve", "Leverancier goedkeuren"], ["qual.requal", "Herkwalificatie starten"]]],
  ["Zendingen", [["ship.create", "Zending aanmaken"], ["ship.edit", "Zending wijzigen (regels, toewijzing, route)"], ["ship.control", "EUDR-controles uitvoeren"], ["ship.risk", "Risico-issues afhandelen"], ["ship.pack", "Evidence pack bevriezen"], ["ship.dds", "DDS-gegevens uit TRACES vastleggen"], ["ship.release", "Zending vrijgeven / vrijgave intrekken"]]],
  ["Beheer", [["adm.master", "Stamdata beheren (landen, houtsoorten, ketenpartnerrollen, documentvereisten)"], ["adm.security", "Gebruikers & gebruikersrollen beheren"], ["adm.rights", "Functies per rol toewijzen"], ["adm.audit", "Auditlog exporteren"]]],
];
export type Perm = "sup.create" | "sup.edit" | "chain.manage" | "src.manage" | "doc.upload" | "doc.review" | "qual.prepare" | "qual.approve" | "qual.requal" | "ship.create" | "ship.edit" | "ship.control" | "ship.risk" | "ship.pack" | "ship.dds" | "ship.release" | "adm.master" | "adm.security" | "adm.rights" | "adm.audit";
export const PERM_LABEL = Object.fromEntries(PERM_GROUPS.flatMap(([, ps]) => ps)) as Record<Perm, string>;
export const ALL_PERMS = PERM_GROUPS.flatMap(([, ps]) => ps.map(([p]) => p));


/* ---- eigen bedrijf (afnemer) ---- */
export interface Company { id: string; name: string; address: string; postal: string; city: string; country: string; reg: string; vat: string; eori: string; contact: string; email: string; phone: string; web: string; markTest: boolean }
export const COMPANY_ID = "BEDRIJF";
export const companyOf = (d: Data): Company | undefined => d.company.find((c) => c.id === COMPANY_ID) ?? d.company[0];
export const companyName = (d: Data) => companyOf(d)?.name.trim() || "Eigen bedrijf";
export function valCompany(v: Record<string, string>): string | null {
  if (!nameOk(v.name ?? "")) return "Bedrijfsnaam moet minimaal 2 tekens en minimaal één letter bevatten.";
  if ((v.name ?? "").trim().length > 255) return "Bedrijfsnaam mag maximaal 255 tekens bevatten.";
  if (v.email && !emOk(v.email)) return "E-mail heeft geen geldig formaat.";
  if (v.phone && digits(v.phone) < 8) return "Telefoonnummer moet minimaal 8 cijfers bevatten.";
  if (v.web && !/^(https?:\/\/)?[^\s.]+\.[^\s]{2,}$/i.test(v.web)) return "Website heeft geen geldig formaat, bijvoorbeeld www.voorbeeld.nl.";
  if (v.eori && !/^[A-Z]{2}[A-Z0-9]{1,15}$/i.test(v.eori.replace(/\s/g, ""))) return "EORI-nummer begint met een landcode van 2 letters, gevolgd door maximaal 15 tekens.";
  return null;
}

/** Collections whose records can carry the Testdata flag. */
export const TEST_COLLS = ["countries", "species", "roles", "reqs", "suppliers", "partners", "concessions", "ops", "areas", "areaSpecies", "docs", "quals", "shipments", "shipLines", "allocs", "routes", "controls", "risks", "packs", "releases"] as const;
export interface Data {
  company: Company[];
  countries: Country[]; species: Species[]; roles: ChainRole[]; reqs: Req[];
  suppliers: Supplier[]; partners: Partner[]; concessions: Concession[]; ops: OpYear[]; areas: Area[];
  areaSpecies: AreaSpecies[]; docs: Doc[]; quals: Qual[]; uroles: URole[]; users: User[];
  shipments: Shipment[]; shipLines: ShipLine[]; allocs: Alloc[]; routes: RouteStop[]; controls: Control[]; risks: Risk[]; packs: Pack[]; releases: Release[];
}
/* ---- shipments ---- */
export interface Shipment { test?: boolean; id: string; sup: string; ref: string; country: string; etd: string; eta: string; pol: string; pod: string; mode: string; vessel: string;
  /** DDS from TRACES */ ddsRef?: string; ddsVer?: string; ddsOn?: string; ddsSt?: string; ddsNote?: string; ddsBy?: string; ddsAt?: string }
export interface ShipLine { test?: boolean; id: string; ship: string; sp: string; vol: number }
export interface Alloc { test?: boolean; id: string; line: string; area: string; vol: number }
export interface RouteStop { test?: boolean; id: string; ship: string; partner: string; seq: number }
export type CtlResult = "OK" | "Issue";
export interface Control { test?: boolean; id: string; ship: string; type: string; result: CtlResult; note: string; by: string; on: string }
export interface Risk { test?: boolean; id: string; ship: string; title: string; ctl: string; desc: string; status: "Open" | "Gesloten"; by: string; on: string; measure: string; closeNote: string; closedBy: string; closedOn: string }
export interface PackItem { doc: string; label: string; req: string; file: string; validTo: string }
export interface Pack { test?: boolean; id: string; ship: string; on: string; by: string; items: PackItem[] }
export interface Release { test?: boolean; id: string; ship: string; prep: string; appr: string; on: string; current: boolean; pack: string; note: string }

/* ============ dates ============ */
export const iso = (d: Date) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
export const TODAY = iso(new Date());
export const addMonths = (d: string, m: number) => { const x = new Date(d + "T00:00:00"); x.setMonth(x.getMonth() + m); return iso(x); };
export const fmt = (d: string) => (d ? d.split("-").reverse().join("-") : "—");



/* ============ lookups ============ */
export const nid = (p: string, arr: { id: string }[]) => {
  let n = arr.length + 1, id: string;
  do { id = p + String(n).padStart(3, "0"); n++; } while (arr.some((x) => x.id === id));
  return id;
};
export const ucan = (d: Data, u: User | undefined, p: Perm) => {
  if (!u || !u.active) return false;
  const r = d.uroles.find((x) => x.id === u.role);
  return !!r && r.active && r.perms.includes(p);
};
export const cName = (d: Data, id: string) => d.countries.find((c) => c.id === id)?.name ?? id;
export const rName = (d: Data, id: string) => d.roles.find((r) => r.id === id)?.name ?? "—";
export const isHolder = (d: Data, p: Partner) => !!d.roles.find((r) => r.id === p.role)?.holder;
const byNo = (a: Partner, b: Partner) => a.no.localeCompare(b.no, "nl", { numeric: true }) || a.name.localeCompare(b.name);
export const partnersOf = (d: Data, sid: string) => d.partners.filter((p) => p.sup === sid).sort(byNo);
export const sortPartners = (ps: Partner[]) => [...ps].sort(byNo);
export const roleOf = (d: Data, p: Partner) => d.roles.find((r) => r.id === p.role);
export const pLabel = (p: Partner | undefined) => (p ? `${p.no ? p.no + " · " : ""}${p.name}` : "");
/** Verbindingen binnen een set partners: voorganger→partner en partner→opvolger (dubbele weg). */
export function chainEdges(ps: Partner[]): [string, string][] {
  const ids = new Set(ps.map((p) => p.id));
  const seen = new Set<string>(); const out: [string, string][] = [];
  const add = (a: string, b: string) => { if (a && b && a !== b && ids.has(a) && ids.has(b) && !seen.has(a + ">" + b)) { seen.add(a + ">" + b); out.push([a, b]); } };
  ps.forEach((p) => { add(p.prev, p.id); add(p.id, p.next); });
  return out;
}
/** True wanneer de verbindingen een kringloop bevatten. */
export function hasCycle(ps: Partner[]): boolean {
  const out = new Map<string, string[]>();
  chainEdges(ps).forEach(([a, b]) => out.set(a, [...(out.get(a) ?? []), b]));
  const st = new Map<string, number>();
  const dfs = (n: string): boolean => {
    st.set(n, 1);
    for (const m of out.get(n) ?? []) { const s = st.get(m); if (s === 1 || (!s && dfs(m))) return true; }
    st.set(n, 2); return false;
  };
  return ps.some((p) => !st.get(p.id) && dfs(p.id));
}
export const nextPartnerNo = (d: Data, sid: string) => String(d.partners.filter((p) => p.sup === sid).reduce((m, p) => Math.max(m, /^\d+$/.test(p.no) ? +p.no : 0), 0) + 1);
export const consOf = (d: Data, pid: string) => d.concessions.filter((c) => c.holder === pid);
export const opsOf = (d: Data, cid: string) => d.ops.filter((o) => o.con === cid).sort((a, b) => a.year - b.year);
export const areasOf = (d: Data, oid: string) => d.areas.filter((a) => a.op === oid);
export const spOf = (d: Data, aid: string) => d.areaSpecies.filter((x) => x.area === aid);
export const reqsFor = (d: Data, scope: Scope, country: string, role: string) =>
  d.reqs.filter((r) => r.active && r.scope === scope && (!r.country || r.country === country) && (!r.role || r.role === role));

export type DocKey = "OK" | "Te beoordelen" | "Ontbreekt" | "Afgekeurd" | "Verlopen";
export function docState(d: Data, r: Req, ent: string): { k: DocKey; doc: Doc | null } {
  const ds = d.docs.filter((x) => x.req === r.id && x.ent === ent);
  const doc = ds[ds.length - 1];
  if (!doc) return { k: "Ontbreekt", doc: null };
  if (doc.status === "Afgekeurd") return { k: "Afgekeurd", doc };
  if (doc.status === "Geüpload") return { k: "Te beoordelen", doc };
  if (r.valReq && (!doc.validTo || doc.validTo < TODAY)) return { k: "Verlopen", doc };
  return { k: "OK", doc };
}

/* ============ qualification rules ============ */
export type Tab = "alg" | "sc" | "src";
export interface Issue { m: string; sub: string; tab: Tab; node: string; block?: boolean }
export type QStatus = "Concept" | "Onvolledig" | "Gereed" | "Goedgekeurd" | "Verlopen";
export interface QResult { issues: Issue[]; st: QStatus; q: Qual | undefined; min: { d: string; n: string } | null }

export function qualify(d: Data, sid: string): QResult {
  const s = d.suppliers.find((x) => x.id === sid)!;
  const I: Issue[] = [];
  let min: { d: string; n: string } | null = null;
  const add = (m: string, tab: Tab, node: string, sub = "", block = false) => I.push({ m, tab, node, sub, block });
  const docIssues = (scope: Scope, ent: string, country: string, role: string, label: string, tab: Tab, node: string) => {
    reqsFor(d, scope, country, role).filter((r) => r.mand).forEach((r) => {
      const st = docState(d, r, ent);
      if (st.k !== "OK") add(`${r.name}: ${st.k.toLowerCase()}`, tab, node, label);
      else if (r.valReq && st.doc?.validTo && (!min || st.doc.validTo < min.d)) min = { d: st.doc.validTo, n: `${r.name} · ${label}` };
    });
  };
  if (!s.reg) add("Registratienummer ontbreekt", "alg", "sup", "Bedrijfsgegevens");
  if (!s.city) add("Plaats ontbreekt", "alg", "sup", "Bedrijfsgegevens");
  if (!s.contact || !s.email) add("Contactpersoon en e-mail invullen", "alg", "sup", "Contact");
  const prof = ["isProducer", "ownsConc", "processes", "chainKnown", "geo"] as const;
  const open = prof.filter((k) => !s[k]).length;
  if (open) add(`${open} profielvraag/-vragen onbeantwoord`, "alg", "sup", "EUDR-profiel");
  if (s.chainKnown === "Nee") add("Supply chain niet bekend", "alg", "sup", "Blokkerend", true);
  if (s.geo === "Nee") add("Geolocatie niet beschikbaar", "alg", "sup", "Blokkerend", true);
  if (!s.prod.length) add("Geen productielanden vastgelegd", "alg", "sup", "EUDR-profiel");
  docIssues("Leverancier", s.id, s.country, "", "Leveranciersdocument", "alg", "sup");
  const ps = partnersOf(d, sid);
  if (!ps.length) add("Geen ketenpartners vastgelegd", "sc", "sup");
  else if (!ps.some((p) => isHolder(d, p))) add("Geen ketenpartner met rol Concessiehouder", "sc", "sup");
  if (s.ownsConc === "Ja" && !ps.some((p) => isHolder(d, p) && p.name.trim().toLowerCase() === s.name.trim().toLowerCase()))
    add("Eigen concessies = Ja: leg de leverancier vast als concessiehouder", "sc", "sup");
  ps.forEach((p) => {
    const pn = "p:" + p.id;
    if (!p.reg) add("Registratienummer ontbreekt", "sc", pn, p.name);
    const rl = roleOf(d, p);
    if (p.prev && !ps.some((x) => x.id === p.prev)) add("Voorgaande ketenpartner bestaat niet meer", "sc", pn, p.name);
    else if (!p.prev && !rl?.noPrev) add("Voorgaande ketenpartner ontbreekt", "sc", pn, p.name);
    if (p.next && !ps.some((x) => x.id === p.next)) add("Opvolgende ketenpartner bestaat niet meer", "sc", pn, p.name);
    else if (!p.next && !rl?.noNext) add("Opvolgende ketenpartner ontbreekt", "sc", pn, p.name);
    docIssues("Ketenpartner", p.id, p.country, p.role, p.name, "sc", pn);
    if (!isHolder(d, p)) return;
    const cs = consOf(d, p.id);
    if (!cs.length) add("Concessiehouder heeft nog geen concessie", "src", pn, p.name);
    cs.forEach((c) => {
      const cn = "c:" + c.id;
      if (!c.to) add("Geldigheid concessie ontbreekt", "src", cn, c.no);
      else if (c.to < TODAY) add("Concessie is verlopen", "src", cn, c.no);
      docIssues("Concessie", c.id, c.country, "", "Concessie " + c.no, "src", cn);
      const os = opsOf(d, c.id);
      if (!os.some((o) => o.to >= TODAY)) add("Geen lopend of toekomstig operationeel jaar", "src", cn, c.no);
      os.forEach((o) => {
        const on = "o:" + o.id;
        if (!o.pao) add("PAO-nummer ontbreekt", "src", on, `${c.no} · ${o.year}`);
        const as = areasOf(d, o.id);
        if (!as.length) add("Operationeel jaar heeft geen kapvak", "src", on, `${c.no} · ${o.year}`);
        as.forEach((a) => {
          const an = "a:" + a.id;
          if (!a.aac) add("AAC-nummer ontbreekt", "src", an, "Kapvak " + a.code);
          if (!spOf(d, a.id).length) add("Geen houtsoort vastgelegd", "src", an, "Kapvak " + a.code);
          docIssues("Kapvak", a.id, c.country, "", "Kapvak " + a.code, "src", an);
        });
      });
    });
  });
  const q = d.quals.find((x) => x.sup === sid && x.current);
  const concept = !ps.length && open === prof.length;
  let st: QStatus;
  if (I.length) st = concept ? "Concept" : "Onvolledig";
  else if (q) st = q.to >= TODAY ? "Goedgekeurd" : "Verlopen";
  else st = "Gereed";
  return { issues: I, st, q, min };
}

/* ============ field validators (from the mockup) ============ */
export const emOk = (v: string) => /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(v);
export const digits = (v: string) => v.replace(/\D/g, "").length;
export const nameOk = (v: string) => v.trim().length >= 2 && /\p{L}/u.test(v);
const posNum = (v: string) => v === "" || Number(v.replace(",", ".")) > 0;
export type V = Record<string, string>;

export function valSup(d: Data, v: V, id: string | null): string | undefined {
  if (!v.name) return "Bedrijfsnaam is verplicht.";
  if (!nameOk(v.name)) return "Bedrijfsnaam moet minimaal 2 tekens en minimaal één letter bevatten.";
  if (!v.country) return "Kies een land.";
  if (!v.reg) return "Registratienummer is verplicht.";
  if (!v.city) return "Plaats is verplicht.";
  if (!v.contact) return "Primaire contactpersoon is verplicht.";
  if (!v.email) return "E-mail is verplicht.";
  if (v.email && !emOk(v.email)) return "E-mail heeft geen geldig formaat.";
  if (v.comp && !emOk(v.comp)) return "Compliance e-mail heeft geen geldig formaat.";
  if (v.phone && !/^[0-9 +\-()]+$/.test(v.phone)) return "Telefoon: alleen cijfers, spaties, +, - en haakjes.";
  if (v.phone && digits(v.phone) < 8) return "Telefoon moet minimaal 8 cijfers bevatten.";
  if (v.phone && digits(v.phone) > 15) return "Telefoon mag maximaal 15 cijfers bevatten.";
  const pq: [string, string][] = [["isProducer", "Rechtstreekse producent"], ["ownsConc", "Eigen concessies"], ["processes", "Verwerkt hout"], ["chainKnown", "Supply chain bekend"], ["geo", "Geolocatie beschikbaar"]];
  const open = pq.filter(([k]) => !v[k]).map(([, l]) => l);
  if (open.length) return `Beantwoord de EUDR-profielvraag/-vragen: ${open.join(", ")}.`;
  if (!v.prod) return "Kies minimaal één productieland.";
  const nn = (s: string) => s.toLowerCase().replace(/[.,]/g, " ").replace(/\s+/g, " ").trim();
  const nr = (s: string) => s.toUpperCase().replace(/[\s.\-/]/g, "");
  const dupN = d.suppliers.find((s) => s.id !== id && s.country === v.country && nn(s.name) === nn(v.name));
  if (dupN) return `Er bestaat al een leverancier met deze naam in dit land (${dupN.id}).`;
  const dupR = v.reg ? d.suppliers.find((s) => s.id !== id && s.country === v.country && s.reg && nr(s.reg) === nr(v.reg)) : undefined;
  if (dupR) return `Dit registratienummer is al in gebruik bij ${dupR.name} (${dupR.id}).`;
}
export function valPartner(d: Data, v: V, sid: string, id: string | null): string | undefined {
  if (!v.name) return "Naam is verplicht.";
  if (!v.role) return "Kies een rol.";
  if (!v.country) return "Kies een land.";
  if (!(v.reg ?? "").trim()) return "Registratienummer is verplicht.";
  const no = (v.no ?? "").trim();
  if (!no) return "Ketenpartnernummer is verplicht.";
  if (no.length > 20) return "Ketenpartnernummer mag maximaal 20 tekens bevatten.";
  const dupNo = d.partners.find((p) => p.sup === sid && p.id !== id && p.no.trim().toLowerCase() === no.toLowerCase());
  if (dupNo) return `Ketenpartnernummer ${no} is al in gebruik bij ${dupNo.name}.`;
  const role = d.roles.find((r) => r.id === v.role);
  if (!v.prev && !role?.noPrev) return `Kies de voorgaande ketenpartner. Alleen bij een rol waarbij dat in Stamdata is toegestaan (zoals Concessiehouder) mag dit veld leeg zijn.`;
  if (!v.next && !role?.noNext) return `Kies de opvolgende ketenpartner. Alleen bij een rol waarbij dat in Stamdata is toegestaan (de laatste schakel naar de afnemer) mag dit veld leeg zijn.`;
  if (id && (v.prev === id || v.next === id)) return "Een ketenpartner kan niet zijn eigen voorganger of opvolger zijn.";
  if (v.prev && v.prev === v.next) return "Voorgaande en opvolgende ketenpartner kunnen niet dezelfde partner zijn.";
  const others = d.partners.filter((p) => p.sup === sid && p.id !== id);
  const self = { id: id ?? "__new", sup: sid, name: v.name, role: v.role, country: v.country, reg: v.reg ?? "", no, prev: v.prev ?? "", next: v.next ?? "" };
  if (hasCycle([...others, self])) return "Deze keuze maakt een kringloop in de keten. Controleer voorganger en opvolger.";
  if (d.partners.some((p) => p.sup === sid && p.id !== id && p.name.toLowerCase() === v.name.toLowerCase() && p.role === v.role)) return "Deze partner bestaat al met deze rol.";
  if (id && consOf(d, id).length && !d.roles.find((r) => r.id === v.role)?.holder) return "Rol kan niet wijzigen: er zijn concessies gekoppeld.";
}
export function valCon(d: Data, v: V, id: string | null): string | undefined {
  if (!v.no) return "Concessienummer is verplicht.";
  if (d.concessions.some((c) => c.id !== id && c.country === v.country && c.no.toLowerCase() === v.no.toLowerCase())) return "Dit concessienummer bestaat al in dit land.";
  if (!posNum(v.ha)) return "Oppervlakte moet groter zijn dan 0.";
  if (!v.to) return "Geldig tot is verplicht.";
  if (v.from && v.to && v.to <= v.from) return "‘Geldig tot’ moet na ‘Geldig van’ liggen.";
  if (id && v.from && v.to && opsOf(d, id).some((o) => o.from < v.from || o.to > v.to)) return "Er zijn operationele jaren buiten deze geldigheid.";
}
export function valOp(d: Data, v: V, cid: string, id: string | null): string | undefined {
  const y = +v.year, cy = new Date().getFullYear();
  if (!/^\d{4}$/.test(v.year) || y < 2020 || y > cy + 2) return `Jaar moet tussen 2020 en ${cy + 2} liggen.`;
  if (opsOf(d, cid).some((o) => o.id !== id && o.year === y)) return "Dit jaar bestaat al voor deze concessie.";
  if (!v.pao) return "PAO-nummer is verplicht.";
  if (!v.from || !v.to) return "Vul de periode in.";
  if (v.to <= v.from) return "‘Geldig tot’ moet na ‘Geldig van’ liggen.";
  const c = d.concessions.find((x) => x.id === cid)!;
  if ((c.from && v.from < c.from) || (c.to && v.to > c.to)) return `Periode moet binnen de geldigheid van de concessie vallen (${fmt(c.from)} t/m ${fmt(c.to)}).`;
}
export function valArea(d: Data, v: V, oid: string, id: string | null): string | undefined {
  if (!v.code) return "Kapvakcode is verplicht.";
  if (areasOf(d, oid).some((a) => a.id !== id && a.code.toLowerCase() === v.code.toLowerCase())) return "Deze kapvakcode bestaat al in dit jaar.";
  if (!v.aac) return "AAC-nummer is verplicht.";
  if (!posNum(v.ha)) return "Oppervlakte moet groter zijn dan 0.";
}


/* ============ master data (stamdata) ============ */
export type MasterKey = "countries" | "species" | "roles" | "reqs";
export const SCOPES: Scope[] = ["Leverancier", "Ketenpartner", "Concessie", "Kapvak", "Zending"];
export const FILE_TYPES = ["PDF", "JPG", "PNG", "GeoJSON"];
const low = (x: string) => x.trim().toLowerCase();

/** Returns a reason when the record is referenced elsewhere (delete not allowed), else "". */
export function masterUsed(d: Data, k: MasterKey, id: string): string {
  if (k === "countries") {
    const n = d.suppliers.filter((s) => s.country === id || s.prod.includes(id)).length + d.partners.filter((p) => p.country === id).length
      + d.concessions.filter((c) => c.country === id).length + d.reqs.filter((r) => r.country === id).length;
    return n ? `Dit land wordt ${n}× gebruikt (leveranciers, ketenpartners, concessies of documentvereisten).` : "";
  }
  if (k === "species") { const n = d.areaSpecies.filter((x) => x.sp === id).length; return n ? `Deze houtsoort is gekoppeld aan ${n} kapvak(ken).` : ""; }
  if (k === "roles") {
    const n = d.partners.filter((p) => p.role === id).length + d.reqs.filter((r) => r.role === id).length;
    return n ? `Deze rol wordt ${n}× gebruikt (ketenpartners of documentvereisten).` : "";
  }
  const n = d.docs.filter((x) => x.req === id).length;
  return n ? `Er zijn al ${n} document(en) geüpload voor dit vereiste.` : "";
}

export function valCountry(d: Data, v: V, id: string | null): string | undefined {
  const code = (v.id ?? "").toUpperCase();
  if (!/^[A-Z]{2}$/.test(code)) return "ISO-code moet precies 2 letters zijn.";
  if (!id && d.countries.some((c) => c.id === code)) return "ISO-code bestaat al.";
  if (!v.name) return "Naam is verplicht.";
  if (d.countries.some((c) => c.id !== id && low(c.name) === low(v.name))) return "Dit land bestaat al.";
}
export function valSpecies(d: Data, v: V, id: string | null): string | undefined {
  if (!v.trade || !v.sci) return "Handelsnaam en wetenschappelijke naam zijn verplicht.";
  if (!/^\d{4}\.\d{2}$/.test(v.cn ?? "")) return "CN-code moet het formaat ####.## hebben (bijv. 4407.29).";
  if (d.species.some((x) => x.id !== id && (low(x.trade) === low(v.trade) || low(x.sci) === low(v.sci)))) return "Handelsnaam of wetenschappelijke naam bestaat al.";
}
export function valRole(d: Data, v: V, id: string | null): string | undefined {
  if (!v.name) return "Rol is verplicht.";
  if (d.roles.some((x) => x.id !== id && low(x.name) === low(v.name))) return "Deze rol bestaat al.";
  const holder = v.holder === "1", active = v.active === "1";
  const after = d.roles.filter((x) => x.id !== id).concat([{ id: id ?? "NEW", name: v.name, holder, noPrev: v.noPrev === "1", noNext: v.noNext === "1", active }]);
  if (!after.some((x) => x.holder && x.active)) return "Er moet minimaal één actieve rol met kenmerk Concessiehouder blijven.";
  const old = id ? d.roles.find((x) => x.id === id) : undefined;
  if (old?.holder && !holder && d.partners.some((p) => p.role === old.id && consOf(d, p.id).length)) return "Kenmerk kan niet uit: er zijn partners met deze rol die concessies hebben.";
}
export function valReq(d: Data, v: V, id: string | null): string | undefined {
  if (!v.name) return "Documentnaam is verplicht.";
  if (!SCOPES.includes(v.scope as Scope)) return "Kies een scope.";
  if (v.role && v.scope !== "Ketenpartner") return "Rol mag alleen gevuld zijn bij scope Ketenpartner.";
  if (!(v.types ?? "").split(",").filter(Boolean).length) return "Kies minimaal één bestandstype.";
  if (d.reqs.some((x) => x.id !== id && low(x.name) === low(v.name) && x.scope === v.scope && x.country === (v.country ?? "") && x.role === (v.role ?? ""))) return "Deze combinatie bestaat al.";
}

/* ============ security (gebruikers, gebruikersrollen, functies per rol) ============ */
const hasP = (roles: URole[], users: User[], p: Perm) => users.some((u) => u.active && roles.some((r) => r.id === u.role && r.active && r.perms.includes(p)));
/** At least one active user must keep both security rights, so nobody locks the app. */
export const secOk = (roles: URole[], users: User[]) => hasP(roles, users, "adm.security") && hasP(roles, users, "adm.rights");
export const SECMSG = "Niet toegestaan: minimaal één actieve gebruiker moet de rechten “Gebruikers & gebruikersrollen beheren” én “Functies per rol toewijzen” houden.";

export function valURole(d: Data, v: V, id: string | null): string | undefined {
  if (!v.name) return "Rolnaam is verplicht.";
  if (v.name.length > 60) return "Rolnaam is maximaal 60 tekens.";
  if ((v.desc ?? "").length > 200) return "Omschrijving is maximaal 200 tekens.";
  if (d.uroles.some((x) => x.id !== id && low(x.name) === low(v.name))) return "Deze rol bestaat al.";
  const old = id ? d.uroles.find((x) => x.id === id) : undefined;
  const rec: URole = { id: id ?? "NEW", name: v.name, desc: v.desc ?? "", perms: old?.perms ?? [], active: v.active === "1" };
  const after = id ? d.uroles.map((x) => (x.id === id ? rec : x)) : [...d.uroles, rec];
  if (!secOk(after, d.users)) return SECMSG;
}
export function valUser(d: Data, v: V, id: string | null): string | undefined {
  if (!v.name || v.name.length < 2) return "Naam is verplicht (minimaal 2 tekens).";
  if (v.name.length > 80) return "Naam is maximaal 80 tekens.";
  if (!v.email || !emOk(v.email) || v.email.length > 254) return "Vul een geldig e-mailadres in.";
  if (!v.role) return "Kies een gebruikersrol.";
  if (d.users.some((x) => x.id !== id && low(x.name) === low(v.name))) return "Er bestaat al een gebruiker met deze naam.";
  if (d.users.some((x) => x.id !== id && low(x.email) === low(v.email))) return "Dit e-mailadres is al in gebruik.";
  const rec: User = { id: id ?? "NEW", name: v.name, email: v.email, role: v.role, active: v.active === "1" };
  const after = id ? d.users.map((x) => (x.id === id ? rec : x)) : [...d.users, rec];
  if (!secOk(d.uroles, after)) return SECMSG;
}
/** Reason a role cannot be deleted, else "". */
export function uroleUsed(d: Data, id: string): string {
  const n = d.users.filter((u) => u.role === id).length;
  return n ? `De rol is gekoppeld aan ${n} gebruiker(s): wijs eerst een andere rol toe of deactiveer de rol.` : "";
}
/** Reason a user cannot be deleted, else "". */
export function userUsed(d: Data, id: string, current: string): string {
  const u = d.users.find((x) => x.id === id);
  if (!u) return "";
  if (id === current) return "Dit is je eigen account; je kunt jezelf niet verwijderen.";
  if (d.quals.some((q) => q.prep === u.name || q.appr === u.name) || d.docs.some((x) => x.by === u.name)) return "De gebruiker komt voor in de historie (kwalificaties of documentbeoordelingen).";
  if (!secOk(d.uroles, d.users.filter((x) => x.id !== id))) return "Dit is de laatste beheerder.";
  return "";
}
