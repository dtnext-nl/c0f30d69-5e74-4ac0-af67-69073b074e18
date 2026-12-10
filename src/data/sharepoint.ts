import { useCallback, useRef, useState } from "react";
import { useQuery, useQueryClient, type QueryClient } from "@tanstack/react-query";
import type { IOperationResult } from "@microsoft/managed-apps/data";
import {
  Auditlog_c27357Service, Bedrijfsgegevens_c27357Service, Concessies_c27357Service, Controles_c27357Service, EvidencePacks_c27357Service, Risicos_c27357Service, Routes_c27357Service, Toewijzingen_c27357Service, Vrijgaven_c27357Service, Zendingen_c27357Service, Zendingregels_c27357Service, Documenten_c27357Service, Documentvereisten_c27357Service, Gebruikers_c27357Service, Gebruikersrollen_c27357Service, Houtsoorten_c27357Service, Ketenpartnerrollen_c27357Service, Landen_c27357Service, KapvakHoutsoorten_c27357Service, Kapvakken_c27357Service,
  Ketenpartners_c27357Service, Kwalificaties_c27357Service, Leveranciers_c27357Service, OperationeleJaren_c27357Service,
} from "../../generated";
import type { IGetAllOptions } from "../../generated/models/CommonModels";
import { logConnectorFailure } from "@/lib/connector-safety";
import { toast } from "sonner";
import { getIdentity } from "./identity";
import { authorize, authorizeInit, authorizeRepair, usersOf, type WriteCheck } from "./access";
import { actionOf, diffData, seal, type AuditChange, type AuditDraft, type AuditEntry } from "./audit";
import { ALL_PERMS, SCOPES, TEST_COLLS, companyOf, type Data, type DocStatus, type PackItem, type Perm, type Scope, type YN } from "./eudr";

type Row = Record<string, unknown>;
interface Svc {
  getAll(o?: IGetAllOptions): Promise<IOperationResult<Row[]>>;
  create(r: Row): Promise<IOperationResult<Row>>;
  update(id: string, f: Row): Promise<IOperationResult<Row>>;
  delete(id: string): Promise<void>;
}
type Coll = "company" | "uroles" | "users" | "countries" | "species" | "roles" | "reqs" | "suppliers" | "partners" | "concessions" | "ops" | "areas" | "areaSpecies" | "docs" | "quals" | "shipments" | "shipLines" | "allocs" | "routes" | "controls" | "risks" | "packs" | "releases";
interface Adapter { coll: Coll; op: string; svc: Svc; key: string; toItem(r: Row): { id: string } | null; toWrite(x: never): Row }

/* ---------- value guards ---------- */
const str = (v: unknown) => (typeof v === "string" ? v : "");
const num = (v: unknown): number | null => (typeof v === "number" && Number.isFinite(v) ? v : null);
const yn = (v: unknown): YN => (v === "Ja" || v === "Nee" ? v : "");
const bool = (v: unknown) => v === true;
const items = (v: unknown): PackItem[] => {
  try {
    const a: unknown = JSON.parse(str(v) || "[]");
    if (!Array.isArray(a)) return [];
    return a.filter((x): x is Record<string, unknown> => !!x && typeof x === "object").map((x) => ({ doc: str(x.doc), label: str(x.label), req: str(x.req), file: str(x.file), validTo: str(x.validTo) }));
  } catch { return []; }
};

const A = (a: Adapter) => a;
const ADAPTERS: Adapter[] = [
  A({ coll: "company", op: "Bedrijfsgegevens_c27357Service", svc: Bedrijfsgegevens_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), name: str(r.Title), address: str(r.Address), postal: str(r.PostalCode), city: str(r.City), country: str(r.Country),
      reg: str(r.RegNo), vat: str(r.VatNo), eori: str(r.EORI), contact: str(r.Contact), email: str(r.Email), phone: str(r.Phone), web: str(r.Website), markTest: bool(r.MarkNewAsTest) } : null),
    toWrite: (x: Data["company"][number]) => ({ Title: x.name, Code: x.id, Address: x.address, PostalCode: x.postal, City: x.city, Country: x.country, RegNo: x.reg,
      VatNo: x.vat, EORI: x.eori, Contact: x.contact, Email: x.email, Phone: x.phone, Website: x.web, MarkNewAsTest: x.markTest }) }),
  A({ coll: "uroles", op: "Gebruikersrollen_c27357Service", svc: Gebruikersrollen_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), name: str(r.Title), desc: str(r.Description),
      perms: str(r.Permissions).split(",").map((p) => p.trim()).filter((p): p is Perm => (ALL_PERMS as string[]).includes(p)), active: bool(r.Active) } : null),
    toWrite: (x: Data["uroles"][number]) => ({ Title: x.name, Code: x.id, Description: x.desc, Permissions: x.perms.join(","), Active: x.active }) }),
  A({ coll: "users", op: "Gebruikers_c27357Service", svc: Gebruikers_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), name: str(r.Title), email: str(r.Email), role: str(r.RoleId), active: bool(r.Active) } : null),
    toWrite: (x: Data["users"][number]) => ({ Title: x.name, Code: x.id, Email: x.email, RoleId: x.role, Active: x.active }) }),
  A({ coll: "countries", op: "Landen_c27357Service", svc: Landen_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), name: str(r.Title), active: bool(r.Active) } : null),
    toWrite: (c: Data["countries"][number]) => ({ Title: c.name, Code: c.id, Active: c.active }) }),
  A({ coll: "species", op: "Houtsoorten_c27357Service", svc: Houtsoorten_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), trade: str(r.Title), sci: str(r.ScientificName), cn: str(r.CNCode), active: bool(r.Active) } : null),
    toWrite: (x: Data["species"][number]) => ({ Title: x.trade, Code: x.id, ScientificName: x.sci, CNCode: x.cn, Active: x.active }) }),
  A({ coll: "roles", op: "Ketenpartnerrollen_c27357Service", svc: Ketenpartnerrollen_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), name: str(r.Title), holder: bool(r.IsHolder), noPrev: bool(r.NoPrevAllowed), noNext: bool(r.NoNextAllowed), active: bool(r.Active) } : null),
    toWrite: (x: Data["roles"][number]) => ({ Title: x.name, Code: x.id, IsHolder: x.holder, NoPrevAllowed: x.noPrev, NoNextAllowed: x.noNext, Active: x.active }) }),
  A({ coll: "reqs", op: "Documentvereisten_c27357Service", svc: Documentvereisten_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => {
      const sc = str(r.Scope) as Scope;
      return str(r.Code) && SCOPES.includes(sc) ? { id: str(r.Code), name: str(r.Title), scope: sc, country: str(r.Country), role: str(r.RoleId),
        mand: bool(r.Mandatory), valReq: bool(r.ValidityRequired), types: str(r.FileTypes).split(",").map((t) => t.trim()).filter(Boolean), active: bool(r.Active) } : null;
    },
    toWrite: (x: Data["reqs"][number]) => ({ Title: x.name, Code: x.id, Scope: x.scope, Country: x.country, RoleId: x.role, Mandatory: x.mand,
      ValidityRequired: x.valReq, FileTypes: x.types.join(","), Active: x.active }) }),
  A({ coll: "suppliers", op: "Leveranciers_c27357Service", svc: Leveranciers_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? {
      id: str(r.Code), name: str(r.Title), country: str(r.Country), reg: str(r.RegNo), tax: str(r.TaxNo), address: str(r.Address), city: str(r.City),
      contact: str(r.Contact), email: str(r.Email), phone: str(r.Phone), comp: str(r.ComplianceEmail),
      prod: str(r.ProductionCountries).split(",").map((s) => s.trim()).filter(Boolean),
      isProducer: yn(r.IsProducer), ownsConc: yn(r.OwnsConcessions), processes: yn(r.ProcessesWood), chainKnown: yn(r.ChainKnown), geo: yn(r.GeoAvailable),
    } : null),
    toWrite: (s: Data["suppliers"][number]) => ({
      Title: s.name, Code: s.id, Country: s.country, RegNo: s.reg, TaxNo: s.tax, Address: s.address, City: s.city, Contact: s.contact, Email: s.email,
      Phone: s.phone, ComplianceEmail: s.comp, ProductionCountries: s.prod.join(","), IsProducer: s.isProducer, OwnsConcessions: s.ownsConc,
      ProcessesWood: s.processes, ChainKnown: s.chainKnown, GeoAvailable: s.geo,
    }) }),
  A({ coll: "partners", op: "Ketenpartners_c27357Service", svc: Ketenpartners_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), sup: str(r.SupplierCode), name: str(r.Title), role: str(r.RoleId), country: str(r.Country), reg: str(r.RegNo),
      no: str(r.PartnerNo), prev: str(r.PrevCode), next: str(r.NextCode) } : null),
    toWrite: (p: Data["partners"][number]) => ({ Title: p.name, Code: p.id, SupplierCode: p.sup, RoleId: p.role, Country: p.country, RegNo: p.reg, PartnerNo: p.no, PrevCode: p.prev, NextCode: p.next }) }),
  A({ coll: "concessions", op: "Concessies_c27357Service", svc: Concessies_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), holder: str(r.HolderCode), no: str(r.Title), country: str(r.Country), region: str(r.Region), ha: num(r.Hectares), from: str(r.ValidFrom), to: str(r.ValidTo) } : null),
    toWrite: (c: Data["concessions"][number]) => ({ Title: c.no, Code: c.id, HolderCode: c.holder, Country: c.country, Region: c.region, Hectares: c.ha, ValidFrom: c.from, ValidTo: c.to }) }),
  A({ coll: "ops", op: "OperationeleJaren_c27357Service", svc: OperationeleJaren_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), con: str(r.ConcessionCode), year: num(r.Year) ?? 0, pao: str(r.PAO), from: str(r.ValidFrom), to: str(r.ValidTo) } : null),
    toWrite: (o: Data["ops"][number]) => ({ Title: String(o.year), Code: o.id, ConcessionCode: o.con, Year: o.year, PAO: o.pao, ValidFrom: o.from, ValidTo: o.to }) }),
  A({ coll: "areas", op: "Kapvakken_c27357Service", svc: Kapvakken_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), op: str(r.OpYearCode), code: str(r.Title), aac: str(r.AAC), ha: num(r.Hectares) } : null),
    toWrite: (a: Data["areas"][number]) => ({ Title: a.code, Code: a.id, OpYearCode: a.op, AAC: a.aac, Hectares: a.ha }) }),
  A({ coll: "areaSpecies", op: "KapvakHoutsoorten_c27357Service", svc: KapvakHoutsoorten_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), area: str(r.AreaCode), sp: str(r.SpeciesId), vol: num(r.Volume) ?? 0 } : null),
    toWrite: (x: Data["areaSpecies"][number]) => ({ Title: x.id, AreaCode: x.area, SpeciesId: x.sp, Volume: x.vol }) }),
  A({ coll: "docs", op: "Documenten_c27357Service", svc: Documenten_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => {
      const st = str(r.Status);
      return str(r.Code) ? { id: str(r.Code), req: str(r.RequirementId), ent: str(r.EntityCode), file: str(r.Title), no: str(r.DocNumber), validTo: str(r.ValidTo),
        status: (st === "Goedgekeurd" || st === "Afgekeurd" ? st : "Geüpload") as DocStatus, by: str(r.ReviewedBy), reason: str(r.RejectReason), fileId: str(r.FileId) } : null;
    },
    toWrite: (d: Data["docs"][number]) => ({ Title: d.file, Code: d.id, RequirementId: d.req, EntityCode: d.ent, DocNumber: d.no, ValidTo: d.validTo, Status: d.status, ReviewedBy: d.by, RejectReason: d.reason, FileId: d.fileId }) }),
  A({ coll: "quals", op: "Kwalificaties_c27357Service", svc: Kwalificaties_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), sup: str(r.SupplierCode), prep: str(r.PreparedBy), appr: str(r.ApprovedBy), on: str(r.ApprovedOn), to: str(r.ValidTo), current: r.IsCurrent === true, note: str(r.Note) } : null),
    toWrite: (q: Data["quals"][number]) => ({ Title: q.id, SupplierCode: q.sup, PreparedBy: q.prep, ApprovedBy: q.appr, ApprovedOn: q.on, ValidTo: q.to, IsCurrent: q.current, Note: q.note }) }),
  A({ coll: "shipments", op: "Zendingen_c27357Service", svc: Zendingen_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), sup: str(r.SupplierCode), ref: str(r.Title), country: str(r.Country), etd: str(r.ETD), eta: str(r.ETA), pol: str(r.POL), pod: str(r.POD), mode: str(r.Mode), vessel: str(r.Vessel),
      ddsRef: str(r.DdsReference), ddsVer: str(r.DdsVerification), ddsOn: str(r.DdsSubmittedOn), ddsSt: str(r.DdsStatus), ddsNote: str(r.DdsNote), ddsBy: str(r.DdsRecordedBy), ddsAt: str(r.DdsRecordedOn) } : null),
    toWrite: (x: Data["shipments"][number]) => ({ Title: x.ref, Code: x.id, SupplierCode: x.sup, Country: x.country, ETD: x.etd, ETA: x.eta, POL: x.pol, POD: x.pod, Mode: x.mode, Vessel: x.vessel,
      DdsReference: x.ddsRef ?? "", DdsVerification: x.ddsVer ?? "", DdsSubmittedOn: x.ddsOn ?? "", DdsStatus: x.ddsSt ?? "", DdsNote: x.ddsNote ?? "", DdsRecordedBy: x.ddsBy ?? "", DdsRecordedOn: x.ddsAt ?? "" }) }),
  A({ coll: "shipLines", op: "Zendingregels_c27357Service", svc: Zendingregels_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), ship: str(r.ShipmentCode), sp: str(r.SpeciesId), vol: num(r.Volume) ?? 0 } : null),
    toWrite: (x: Data["shipLines"][number]) => ({ Title: x.id, ShipmentCode: x.ship, SpeciesId: x.sp, Volume: x.vol }) }),
  A({ coll: "allocs", op: "Toewijzingen_c27357Service", svc: Toewijzingen_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), line: str(r.LineCode), area: str(r.AreaCode), vol: num(r.Volume) ?? 0 } : null),
    toWrite: (x: Data["allocs"][number]) => ({ Title: x.id, LineCode: x.line, AreaCode: x.area, Volume: x.vol }) }),
  A({ coll: "routes", op: "Routes_c27357Service", svc: Routes_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), ship: str(r.ShipmentCode), partner: str(r.PartnerCode), seq: num(r.Seq) ?? 1 } : null),
    toWrite: (x: Data["routes"][number]) => ({ Title: x.id, ShipmentCode: x.ship, PartnerCode: x.partner, Seq: x.seq }) }),
  A({ coll: "controls", op: "Controles_c27357Service", svc: Controles_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) && (r.Result === "OK" || r.Result === "Issue") ? { id: str(r.Title), ship: str(r.ShipmentCode), type: str(r.ControlType), result: r.Result, note: str(r.Note), by: str(r.AssessedBy), on: str(r.AssessedOn) } : null),
    toWrite: (x: Data["controls"][number]) => ({ Title: x.id, ShipmentCode: x.ship, ControlType: x.type, Result: x.result, Note: x.note, AssessedBy: x.by, AssessedOn: x.on }) }),
  A({ coll: "risks", op: "Risicos_c27357Service", svc: Risicos_c27357Service as unknown as Svc, key: "Code",
    toItem: (r) => (str(r.Code) ? { id: str(r.Code), ship: str(r.ShipmentCode), title: str(r.Title), ctl: str(r.ControlType), desc: str(r.Description), status: r.Status === "Gesloten" ? "Gesloten" : "Open",
      by: str(r.RaisedBy), on: str(r.RaisedOn), measure: str(r.Measure), closeNote: str(r.CloseNote), closedBy: str(r.ClosedBy), closedOn: str(r.ClosedOn) } : null),
    toWrite: (x: Data["risks"][number]) => ({ Title: x.title, Code: x.id, ShipmentCode: x.ship, ControlType: x.ctl, Description: x.desc, Status: x.status, RaisedBy: x.by, RaisedOn: x.on,
      Measure: x.measure, CloseNote: x.closeNote, ClosedBy: x.closedBy, ClosedOn: x.closedOn }) }),
  A({ coll: "packs", op: "EvidencePacks_c27357Service", svc: EvidencePacks_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), ship: str(r.ShipmentCode), on: str(r.FrozenOn), by: str(r.FrozenBy), items: items(r.Items) } : null),
    toWrite: (x: Data["packs"][number]) => ({ Title: x.id, ShipmentCode: x.ship, FrozenOn: x.on, FrozenBy: x.by, Items: JSON.stringify(x.items) }) }),
  A({ coll: "releases", op: "Vrijgaven_c27357Service", svc: Vrijgaven_c27357Service as unknown as Svc, key: "Title",
    toItem: (r) => (str(r.Title) ? { id: str(r.Title), ship: str(r.ShipmentCode), prep: str(r.PreparedBy), appr: str(r.ApprovedBy), on: str(r.ReleasedOn), current: bool(r.IsCurrent), pack: str(r.PackCode), note: str(r.Note) } : null),
    toWrite: (x: Data["releases"][number]) => ({ Title: x.id, ShipmentCode: x.ship, PreparedBy: x.prep, ApprovedBy: x.appr, ReleasedOn: x.on, IsCurrent: x.current, PackCode: x.pack, Note: x.note }) }),
];

/* Testdata flag: read/written as IsTestData on every flaggable list (only written when set, so normal records stay unchanged). */
ADAPTERS.forEach((a) => {
  if (!(TEST_COLLS as readonly string[]).includes(a.coll)) return;
  const ti = a.toItem, tw = a.toWrite;
  a.toItem = (r) => { const it = ti(r); return it && r.IsTestData === true ? { ...it, test: true } : it; };
  a.toWrite = (x: never) => ({ ...tw(x), ...((x as { test?: boolean }).test ? { IsTestData: true } : {}) });
});
/** Keeps the Testdata flag on records that an edit rebuilt without it, and flags new records
    while the company setting "Nieuwe data kenmerken als testdata" is on. */
function keepTestFlag(prev: Data, next: Data) {
  if (companyOf(next)?.markTest) {
    TEST_COLLS.forEach((c) => {
      const old = new Set((prev[c] as { id: string }[]).map((x) => x.id));
      (next[c] as { id: string; test?: boolean }[]).forEach((x) => { if (!old.has(x.id) && x.test === undefined) x.test = true; });
    });
  }
  TEST_COLLS.forEach((c) => {
    const flagged = new Set((prev[c] as { id: string; test?: boolean }[]).filter((x) => x.test).map((x) => x.id));
    if (!flagged.size) return;
    (next[c] as { id: string; test?: boolean }[]).forEach((x) => { if (flagged.has(x.id) && x.test === undefined) x.test = true; });
  });
}

/* ---------- load (all pages; the user confirmed the data set is small) ---------- */
interface Loaded { data: Data; ids: Record<string, string> }
const PAGE = 500;

async function loadList(a: Adapter, ids: Record<string, string>) {
  const items: { id: string }[] = [];
  let cursor: string | undefined;
  for (let page = 0; page < 200; page++) {
    const res = await a.svc.getAll({ maxPageSize: PAGE, skipToken: cursor });
    if (!res.success) { logConnectorFailure(`${a.op}.getAll`, "table", res.error); throw res.error; }
    if (!Array.isArray(res.data)) throw new Error("Invalid connector row collection.");
    for (const r of res.data) {
      const it = a.toItem(r);
      const spId = typeof r.ID === "number" ? String(r.ID) : "";
      if (it && spId) { items.push(it); ids[`${a.coll}:${it.id}`] = spId; }
    }
    const t: unknown = res.skipToken;
    if (t === null || t === undefined || t === "") return items;
    if (typeof t !== "string" || !/\S/.test(t)) throw new Error("Unable to prepare the next page.");
    cursor = t;
  }
  throw new Error("Too many pages.");
}

async function loadAll(): Promise<Loaded> {
  const ids: Record<string, string> = {};
  const lists = await Promise.all(ADAPTERS.map((a) => loadList(a, ids)));
  const data = {
    company: [], uroles: [], users: [], countries: [], species: [], roles: [], reqs: [], suppliers: [], partners: [], concessions: [], ops: [], areas: [], areaSpecies: [], docs: [], quals: [],
    shipments: [], shipLines: [], allocs: [], routes: [], controls: [], risks: [], packs: [], releases: [],
  } as Data;
  ADAPTERS.forEach((a, i) => { (data as unknown as Record<Coll, unknown>)[a.coll] = lists[i]; });
  return { data, ids };
}

/* ---------- writes with read-back ---------- */
const same = (a: unknown, b: unknown) => {
  const n = (v: unknown) => (v === null || v === undefined ? "" : typeof v === "string" ? v.trim() : v);
  return n(a) === n(b);
};
function verify(op: string, sent: Row, back: Row | undefined): boolean {
  if (!back) return true; // accepted; no echo to compare
  const bad = Object.keys(sent).filter((k) => !same(sent[k], back[k]));
  if (bad.length) { console.error("write read-back mismatch", { operation: op, fields: bad, kind: "dropped-or-changed" }); return false; }
  return true;
}

/** Runs tasks with a small concurrency limit (large batches such as test data stay fast without flooding the site). */
async function pool(tasks: (() => Promise<void>)[], n = 6) {
  let i = 0;
  await Promise.all(Array.from({ length: Math.min(n, tasks.length) }, async () => { while (i < tasks.length) { const t = tasks[i++]; await t(); } }));
}
export type Progress = (done: number, total: number) => void;

async function persist(cur: Loaded, next: Data, onProgress?: Progress): Promise<{ ok: boolean; ids: Record<string, string> }> {
  const ids = { ...cur.ids };
  let ok = true;
  const plan: { a: Adapter; dels: (() => Promise<void>)[]; puts: (() => Promise<void>)[] }[] = [];
  let total = 0, done = 0;
  const tick = () => { done++; onProgress?.(done, total); };
  for (const a of ADAPTERS) {
    const prev = new Map((cur.data[a.coll] as { id: string }[]).map((x) => [x.id, x]));
    const now = new Map((next[a.coll] as { id: string }[]).map((x) => [x.id, x]));
    const dels: (() => Promise<void>)[] = [], puts: (() => Promise<void>)[] = [];
    for (const [id] of prev) {
      if (now.has(id)) continue;
      const sp = ids[`${a.coll}:${id}`];
      if (!sp) continue;
      dels.push(async () => {
        try { await a.svc.delete(sp); delete ids[`${a.coll}:${id}`]; } catch (e) { logConnectorFailure(`${a.op}.delete`, "table", e); ok = false; }
        tick();
      });
    }
    for (const [id, item] of now) {
      const w = a.toWrite(item as never);
      const old = prev.get(id);
      if (!old) {
        puts.push(async () => {
          const res = await a.svc.create(w);
          tick();
          if (!res.success) { logConnectorFailure(`${a.op}.create`, "table", res.error); ok = false; return; }
          if (!verify(`${a.op}.create`, w, res.data)) ok = false;
          if (typeof res.data?.ID === "number") ids[`${a.coll}:${id}`] = String(res.data.ID);
        });
        continue;
      }
      const ow = a.toWrite(old as never);
      const changed: Row = {};
      Object.keys(w).forEach((k) => { if (!same(w[k], ow[k])) changed[k] = w[k]; });
      if (!Object.keys(changed).length) continue;
      const sp = ids[`${a.coll}:${id}`];
      if (!sp) { ok = false; continue; }
      puts.push(async () => {
        const res = await a.svc.update(sp, changed);
        tick();
        if (!res.success) { logConnectorFailure(`${a.op}.update`, "table", res.error); ok = false; return; }
        if (!verify(`${a.op}.update`, changed, res.data)) ok = false;
      });
    }
    total += dels.length + puts.length;
    plan.push({ a, dels, puts });
  }
  onProgress?.(0, total);
  for (const p of plan) { await pool(p.dels); await pool(p.puts); }
  return { ok, ids };
}

/* ---------- audit log (append-only, hash-chained) ---------- */
const AuditSvc = Auditlog_c27357Service as unknown as Svc;
export const AQK = ["eudr", "audit", "c27357", "v1"] as const;
const EMPTY_LABEL = "\u2014";
const changesOf = (v: unknown): AuditChange[] => {
  try {
    const a: unknown = JSON.parse(str(v) || "[]");
    if (!Array.isArray(a)) return [];
    return a.filter((x): x is Record<string, unknown> => !!x && typeof x === "object").map((x) => ({ f: str(x.f), o: str(x.o), n: str(x.n) }));
  } catch { return []; }
};
const toAudit = (r: Row): AuditEntry | null => {
  const seq = num(r.Seq);
  if (seq == null || !str(r.Hash)) return null;
  const t = str(r.Title);
  return { seq, ts: str(r.Ts), user: str(r.UserName), role: str(r.RoleName), action: str(r.Action), type: str(r.EntryType), coll: str(r.Coll), rid: str(r.RecordId),
    label: t === EMPTY_LABEL ? "" : t, changes: changesOf(r.Changes), prev: str(r.PrevHash), hash: str(r.Hash),
    test: r.IsTestData === true, spId: typeof r.ID === "number" ? String(r.ID) : "" };
};
export async function loadAudit(): Promise<AuditEntry[]> {
  const out: AuditEntry[] = [];
  let cursor: string | undefined;
  for (let page = 0; page < 400; page++) {
    const res = await AuditSvc.getAll({ maxPageSize: PAGE, skipToken: cursor });
    if (!res.success) { logConnectorFailure("Auditlog_c27357Service.getAll", "table", res.error); throw res.error; }
    if (!Array.isArray(res.data)) throw new Error("Invalid connector row collection.");
    res.data.forEach((r) => { const e = toAudit(r); if (e) out.push(e); });
    const t: unknown = res.skipToken;
    if (t === null || t === undefined || t === "") return out.sort((a, b) => a.seq - b.seq);
    if (typeof t !== "string" || !/\S/.test(t)) throw new Error("Unable to prepare the next page.");
    cursor = t;
  }
  throw new Error("Too many pages.");
}
const cut = (x: string, n = 255) => (x.length > n ? x.slice(0, n - 1) + "…" : x);
let auditChain: Promise<unknown> = Promise.resolve();
/** Appends drafts to the audit list, after re-reading the latest chain head. */
function appendAudit(qc: QueryClient, drafts: AuditDraft[], who: { user: string; role: string }): Promise<boolean> {
  const run = async () => {
    if (!drafts.length) return true;
    try {
      const list = [...await qc.fetchQuery({ queryKey: AQK, queryFn: loadAudit, staleTime: 0 })];
      const todo: AuditDraft[] = list.length ? drafts : [{ action: "Auditlog gestart", type: "Systeem", coll: "", rid: "", label: "Startsituatie vastgelegd", changes: [] }, ...drafts];
      let ok = true;
      for (const d of todo) {
        const draft = { ...d, action: cut(d.action), label: cut(d.label), rid: cut(d.rid), changes: d.changes.map((c) => ({ f: c.f, o: cut(c.o, 2000), n: cut(c.n, 2000) })) };
        const { test, ...plain } = draft;
        const e: AuditEntry = { ...seal(list[list.length - 1], plain, cut(who.user), cut(who.role), new Date().toISOString()), test: !!test };
        const res = await AuditSvc.create({ Title: e.label || EMPTY_LABEL, Seq: e.seq, Ts: e.ts, UserName: e.user, RoleName: e.role, Action: e.action, EntryType: e.type,
          Coll: e.coll, RecordId: e.rid, Changes: JSON.stringify(e.changes), PrevHash: e.prev, Hash: e.hash, ...(e.test ? { IsTestData: true } : {}) });
        if (!res.success) { logConnectorFailure("Auditlog_c27357Service.create", "table", res.error); ok = false; break; }
        if (typeof res.data?.ID === "number") e.spId = String(res.data.ID);
        list.push(e);
      }
      qc.setQueryData(AQK, list);
      return ok;
    } catch (e) {
      logConnectorFailure("audit.append", "table", e);
      return false;
    }
  };
  const p = auditChain.then(run, run);
  auditChain = p;
  return p;
}
/** Deletes every audit line marked as test (runs after pending audit writes). */
export function purgeTestAudit(qc: QueryClient, onProgress?: Progress): Promise<{ ok: boolean; n: number }> {
  const run = async () => {
    try {
      const list = await qc.fetchQuery({ queryKey: AQK, queryFn: loadAudit, staleTime: 0 });
      const gone = list.filter((e) => e.test && e.spId);
      let ok = true, done = 0;
      const deleted = new Set<string>();
      onProgress?.(0, gone.length);
      await pool(gone.map((e) => async () => {
        try { await AuditSvc.delete(e.spId!); deleted.add(e.spId!); } catch (err) { logConnectorFailure("Auditlog_c27357Service.delete", "table", err); ok = false; }
        onProgress?.(++done, gone.length);
      }));
      qc.setQueryData(AQK, list.filter((e) => !e.spId || !deleted.has(e.spId)));
      return { ok, n: deleted.size };
    } catch (e) {
      logConnectorFailure("audit.purge", "table", e);
      return { ok: false, n: 0 };
    }
  };
  const p = auditChain.then(run, run);
  auditChain = p;
  return p;
}
export function usePurgeTestAudit() {
  const qc = useQueryClient();
  return useCallback(async (onProgress?: Progress) => {
    if (!(await checkRight("adm.master"))) { toast.error("Geweigerd: je rol mist het recht om testdata te verwijderen."); return { ok: false, n: 0 }; }
    return purgeTestAudit(qc, onProgress);
  }, [qc]);
}
/** Marks drafts as test when test mode is on or the record itself is test data. */
function markDrafts(drafts: AuditDraft[], prev: Data, next: Data): AuditDraft[] {
  const mode = !!companyOf(next)?.markTest || !!companyOf(prev)?.markTest;
  const isTest = (c: string, id: string) => [prev, next].some((x) => ((x as unknown as Record<string, { id: string; test?: boolean }[]>)[c] ?? []).some((r) => r.id === id && r.test));
  return drafts.map((dr) => (dr.test !== undefined ? dr : (dr.coll === "users" || dr.coll === "uroles") ? { ...dr, test: false } : { ...dr, test: mode || (!!dr.coll && isTest(dr.coll, dr.rid)) }));
}
/** Audit "who": always the verified sign-in, named as registered in the app when possible. */
const whoOf = (d: Data) => {
  const idn = getIdentity();
  const u = usersOf(d.users, idn)[0];
  return { user: u?.name ?? (idn ? `${idn.name} (${idn.email})` : "—"), role: d.uroles.find((r) => r.id === u?.role)?.name ?? "—" };
};
/** Fresh read of users and roles, so every security decision uses the current registration in SharePoint. */
async function loadSec(): Promise<Pick<Data, "users" | "uroles">> {
  const ids: Record<string, string> = {};
  const [users, uroles] = await Promise.all(["users", "uroles"].map((c) => loadList(ADAPTERS.find((a) => a.coll === c)!, ids)));
  return { users: users as Data["users"], uroles: uroles as Data["uroles"] };
}
/** Appends audit lines as the signed-in user (security events, sign-ins). */
export function useAppendAudit() {
  const qc = useQueryClient();
  return useCallback((d: Data, drafts: AuditDraft[]) => appendAudit(qc, drafts, whoOf(d)), [qc]);
}
export function useAudit() {
  return useQuery({ queryKey: AQK, queryFn: loadAudit, staleTime: 15_000, retry: 1 });
}
/** Logs this session's sign-in (once per browser session) or a refused sign-in. */
export function useLogSession() {
  const qc = useQueryClient();
  return useCallback((d: Data, ok: boolean, label: string, rid = "") => {
    const idn = getIdentity();
    if (!idn) return;
    const key = `eudr-signin-${ok ? "ok" : "deny"}-${idn.email}`;
    try { if (sessionStorage.getItem(key)) return; sessionStorage.setItem(key, "1"); } catch { /* storage unavailable: log anyway */ }
    void appendAudit(qc, [{ action: ok ? "Aangemeld" : "Aanmelding geweigerd", type: ok ? "Aanmelding" : "Geweigerd", coll: "users", rid, label, changes: [], test: ok ? !!companyOf(d)?.markTest : false }], whoOf(d));
  }, [qc]);
}

/* ---------- write authorization ---------- */
export interface UpdateOpts { audit?: AuditDraft[]; progress?: Progress; /** right that authorizes a bulk action (test data) */ perm?: Perm; init?: boolean; repair?: boolean }
async function checkWrite(prev: Data, next: Data, opts?: UpdateOpts): Promise<WriteCheck> {
  const idn = getIdentity();
  if (!idn) return { ok: false, reason: "Geweigerd: je aanmelding is niet bevestigd.", coll: "" };
  let sec: Pick<Data, "users" | "uroles">;
  try { sec = await loadSec(); } catch { return { ok: false, reason: "Geweigerd: je rechten konden niet opnieuw worden gecontroleerd. Probeer het opnieuw.", coll: "" }; }
  const fresh = { ...prev, ...sec };
  if (opts?.init) return authorizeInit(fresh, next, idn);
  const mine = usersOf(sec.users, idn);
  const me = mine.length === 1 ? mine[0] : undefined;
  if (opts?.repair) return authorizeRepair(fresh, next, me);
  return authorize(prev, next, me, sec.uroles, opts?.perm);
}
/** Re-checks a single right against the fresh registration (actions outside the record lists). */
export async function checkRight(p: Perm): Promise<boolean> {
  const idn = getIdentity();
  if (!idn) return false;
  try {
    const sec = await loadSec();
    const mine = usersOf(sec.users, idn);
    const me = mine.length === 1 && mine[0].active ? mine[0] : undefined;
    const r = me && sec.uroles.find((x) => x.id === me.role && x.active);
    return !!r && r.perms.includes(p);
  } catch { return false; }
}

/* ---------- hook ---------- */
const QK = ["eudr", "sharepoint", "c27357", "v6", PAGE] as const;
export type SaveState = "ok" | "saving" | "failed";

export function useRecords() {
  const qc = useQueryClient();
  const q = useQuery({ queryKey: QK, queryFn: loadAll, staleTime: 30_000, retry: 1 });
  const [state, setState] = useState<SaveState>("ok");
  const chain = useRef<Promise<unknown>>(Promise.resolve());
  const pending = useRef(0);

  /** opts.audit replaces the per-record audit lines (used for bulk actions); opts.progress reports saved records. */
  const update = useCallback((fn: (d: Data) => Data, action = "Wijziging", opts?: UpdateOpts): Promise<boolean> => {
    const run = async () => {
      const cur = qc.getQueryData<Loaded>(QK);
      if (!cur) return false;
      const next = fn(structuredClone(cur.data));
      keepTestFlag(cur.data, next);
      const chk = await checkWrite(cur.data, next, opts);
      if (!chk.ok) {
        toast.error(chk.reason);
        void appendAudit(qc, [{ action: cut(`Geweigerd: ${actionOf(action)}`), type: "Geweigerd", coll: chk.coll, rid: "", label: chk.reason, changes: [], test: false }], whoOf(cur.data));
        return false;
      }
      qc.setQueryData<Loaded>(QK, { ...cur, data: next });
      pending.current++;
      setState("saving");
      let ok = false;
      try {
        const r = await persist(cur, next, opts?.progress);
        ok = r.ok;
        if (ok) void appendAudit(qc, markDrafts(opts?.audit ?? diffData(cur.data, next, actionOf(action)), cur.data, next), whoOf(cur.data));
        qc.setQueryData<Loaded>(QK, (c) => (c ? { ...c, ids: { ...c.ids, ...r.ids } } : c));
      } catch (e) {
        logConnectorFailure("persist", "table", e);
      } finally {
        pending.current--;
        await qc.invalidateQueries({ queryKey: QK });
        setState(ok ? (pending.current ? "saving" : "ok") : "failed");
      }
      return ok;
    };
    const p = chain.current.then(run, run);
    chain.current = p;
    return p;
  }, [qc]);

  return { query: q, data: q.data?.data, state, update };
}
