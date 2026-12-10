import { CTL } from "./ship";
import type { Data } from "./eudr";

/** One append-only audit line (stored in SharePoint, chained by hash). */
export interface AuditChange { f: string; o: string; n: string }
export type AuditType = "Aangemaakt" | "Gewijzigd" | "Verwijderd" | "Systeem" | "Aanmelding" | "Geweigerd";
export interface AuditEntry {
  seq: number; ts: string; user: string; role: string; action: string; type: AuditType | string;
  coll: string; rid: string; label: string; changes: AuditChange[]; prev: string; hash: string;
  /** Created in test mode or about a test record (not part of the hash). */ test?: boolean; spId?: string;
}
export type AuditDraft = Pick<AuditEntry, "action" | "type" | "coll" | "rid" | "label" | "changes" | "test">;

export const COLL: Record<string, string> = {
  company: "Bedrijfsgegevens",
  countries: "Land", species: "Houtsoort", roles: "Ketenpartnerrol", reqs: "Documentvereiste", suppliers: "Leverancier", partners: "Ketenpartner", concessions: "Concessie",
  ops: "Operationeel jaar", areas: "Kapvak", areaSpecies: "Houtsoort per kapvak", docs: "Document", quals: "Kwalificatie", uroles: "Gebruikersrol", users: "Gebruiker",
  shipments: "Zending", shipLines: "Zendingregel", allocs: "Bronallocatie", routes: "Zendingroute", controls: "EUDR-controle", risks: "Risico-issue", packs: "Evidence pack", releases: "Vrijgave zending",
};
const FLBL: Record<string, string> = {
  name: "Naam", country: "Land", reg: "Registratienummer", tax: "Fiscaal nummer", address: "Adres", city: "Plaats", contact: "Contactpersoon", email: "E-mail", phone: "Telefoon",
  comp: "Compliance e-mail", prod: "Productielanden", isProducer: "Rechtstreekse producent", ownsConc: "Eigen concessies", processes: "Verwerkt hout", chainKnown: "Supply chain bekend",
  geo: "Geolocatie beschikbaar", role: "Rol", seq: "Volgorde", holder: "Concessiehouder", no: "Nummer", region: "Regio", ha: "Oppervlakte (ha)", from: "Geldig van", to: "Geldig tot",
  year: "Jaar", pao: "PAO-nummer", code: "Code", aac: "AAC-nummer", area: "Kapvak", sp: "Houtsoort", vol: "Volume (m³)", req: "Vereiste", ent: "Gekoppeld aan", file: "Bestand",
  validTo: "Geldig tot", status: "Status", by: "Door", reason: "Afkeurreden", sup: "Leverancier", prep: "Voorbereid door", appr: "Goedgekeurd door", on: "Datum", current: "Actueel",
  note: "Opmerking", trade: "Handelsnaam", sci: "Wetenschappelijke naam", cn: "CN-code", active: "Actief", scope: "Scope", mand: "Verplicht", valReq: "Geldigheid vereist",
  types: "Bestandstypes", desc: "Omschrijving", perms: "Functies", op: "Operationeel jaar", con: "Concessie", ship: "Zending", ref: "Referentie", etd: "Vertrekdatum",
  eta: "Aankomstdatum", pol: "Haven van laden", pod: "Haven van aankomst", mode: "Transportwijze", vessel: "Schip / vervoerder", line: "Zendingregel", partner: "Partner",
  result: "Resultaat", title: "Omschrijving", measure: "Maatregel", closeNote: "Onderbouwing sluiten", closedBy: "Gesloten door", closedOn: "Gesloten op", items: "Inhoud",
  pack: "Evidence pack", type: "Soort", ctl: "Controle", postal: "Postcode", prev: "Voorgaande ketenpartner", next: "Opvolgende ketenpartner", noPrev: "Voorganger mag leeg", noNext: "Opvolger mag leeg", vat: "Btw-nummer", test: "Testdata", markTest: "Nieuwe data kenmerken als testdata", eori: "EORI-nummer", web: "Website",
  ddsRef: "DDS-referentienummer", ddsVer: "DDS-verificatienummer", ddsOn: "DDS ingediend op", ddsSt: "DDS-status TRACES", ddsNote: "DDS-opmerking", ddsBy: "DDS vastgelegd door", ddsAt: "DDS vastgelegd op",
};
export const fmtV = (v: unknown): string =>
  Array.isArray(v) ? (v.length && typeof v[0] === "object" ? `${v.length} items` : v.join(", ")) : v === true ? "Ja" : v === false ? "Nee" : v == null || v === "" ? "—" : String(v);

type R = Record<string, unknown> & { id: string };
const s = (v: unknown) => (v == null ? "" : String(v));
function recLabel(d: Data, c: string, r: R): string {
  const sp = (id: unknown) => d.species.find((x) => x.id === id)?.trade ?? s(id);
  const area = (id: unknown) => d.areas.find((a) => a.id === id)?.code ?? s(id);
  switch (c) {
    case "shipments": return r.id + (r.ref ? " · " + s(r.ref) : "");
    case "shipLines": return `${s(r.ship)} · ${sp(r.sp)}`;
    case "allocs": return `${s(r.line)} → ${area(r.area)}`;
    case "routes": return `${s(r.ship)} · ${d.partners.find((p) => p.id === r.partner)?.name ?? s(r.partner)}`;
    case "controls": return `${s(r.ship)} · ${CTL.find((x) => x[0] === r.type)?.[1] ?? s(r.type)}`;
    case "risks": return `${r.id} · ${s(r.title)}`;
    case "packs": case "releases": return `${r.id} · ${s(r.ship)}`;
    case "docs": return s(r.file);
    case "quals": return `${r.id} · ${d.suppliers.find((x) => x.id === r.sup)?.name ?? s(r.sup)}`;
    case "areaSpecies": return `${area(r.area)} · ${sp(r.sp)}`;
    case "ops": return s(r.year) + (r.pao ? " · " + s(r.pao) : "");
    default: return s(r.name || r.no || r.code || r.trade || r.id);
  }
}

/** Field-level differences between two data snapshots, as audit drafts. */
export function diffData(a: Data, b: Data, action: string): AuditDraft[] {
  const out: AuditDraft[] = [];
  Object.keys(COLL).forEach((c) => {
    const A = ((a as unknown as Record<string, R[]>)[c] ?? []), B = ((b as unknown as Record<string, R[]>)[c] ?? []);
    const am = new Map(A.map((r) => [r.id, r])), bm = new Map(B.map((r) => [r.id, r]));
    B.forEach((r) => {
      const o = am.get(r.id);
      if (!o) {
        out.push({ action, type: "Aangemaakt", coll: c, rid: r.id, label: recLabel(b, c, r),
          changes: Object.keys(r).filter((k) => k !== "id" && fmtV(r[k]) !== "—").map((k) => ({ f: FLBL[k] ?? k, o: "", n: fmtV(r[k]) })) });
        return;
      }
      const ch = [...new Set([...Object.keys(o), ...Object.keys(r)])].filter((k) => JSON.stringify(o[k]) !== JSON.stringify(r[k])).map((k) => ({ f: FLBL[k] ?? k, o: fmtV(o[k]), n: fmtV(r[k]) }));
      if (ch.length) out.push({ action, type: "Gewijzigd", coll: c, rid: r.id, label: recLabel(b, c, r), changes: ch });
    });
    A.forEach((r) => { if (!bm.has(r.id)) out.push({ action, type: "Verwijderd", coll: c, rid: r.id, label: recLabel(a, c, r), changes: [] }); });
  });
  return out;
}

/* ---------- hash chain (same scheme as the mockup) ---------- */
export function hash(x: string): string {
  let h1 = 0x811c9dc5, h2 = 0x9e3779b9;
  for (let i = 0; i < x.length; i++) { const c = x.charCodeAt(i); h1 = Math.imul(h1 ^ c, 16777619); h2 = Math.imul(h2 ^ c, 2246822507); }
  return (h1 >>> 0).toString(16).padStart(8, "0") + (h2 >>> 0).toString(16).padStart(8, "0");
}
export const body = (e: Omit<AuditEntry, "hash">) => JSON.stringify([e.seq, e.ts, e.user, e.role, e.action, e.type, e.coll, e.rid, e.label, e.changes, e.prev]);
export function seal(prev: AuditEntry | undefined, draft: AuditDraft, user: string, role: string, ts: string): AuditEntry {
  const e = { seq: (prev?.seq ?? 0) + 1, ts, user, role, ...draft, prev: prev?.hash ?? "GENESIS" };
  return { ...e, hash: hash(body(e)) };
}
export function verifyChain(list: AuditEntry[]): { ok: true } | { ok: false; at: number } {
  let prev = "GENESIS";
  for (let i = 0; i < list.length; i++) {
    const e = list[i];
    if (e.seq !== i + 1 || e.prev !== prev || hash(body(e)) !== e.hash) return { ok: false, at: i + 1 };
    prev = e.hash;
  }
  return { ok: true };
}
/** "Regel toegevoegd: wijs nu …" → "Regel toegevoegd" */
export const actionOf = (msg: string) => msg.split(/[:.](?:\s|$)/)[0].trim() || "Wijziging";
