import { useMemo, useRef, useState, type ReactNode } from "react";
import { Link, useNavigate, useParams } from "react-router-dom";
import { AlertTriangle, ArrowLeft, ArrowRight, Check, FileCheck2, Lock, Pencil, Plus, Search, Snowflake, Trash2, Undo2, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { NativeSelect, NativeSelectOption } from "@/components/ui/native-select";
import { Table, TableBody, TableCaption, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { ChainFlow } from "@/components/chain-flow";
import { LiveStatus } from "@/components/live-status";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useMe } from "@/components/user-switcher";
import { useConfirm } from "@/hooks/use-confirm";
import { useRecords, type SaveState } from "@/data/sharepoint";
import { cn } from "@/lib/utils";
import { PERM_LABEL, TODAY, cName, chainEdges, companyName, pLabel, sortPartners, fmt, nid, qualify, rName, ucan, type Data, type Perm, type Shipment } from "@/data/eudr";
import {
  CTL, DDS_ST, MODES, allocSum, ddsGap, valDds, allocsOf, areaCtx, fmtN, linesOf, num, partnerOpen, r3, renumber, routeOf, shipCheck, shipVol, supAreas, supSpecies, valLine, valShip,
  type SStatus, type STab, type ShipResult,
} from "@/data/ship";
import { DocsBlock, FormDialog, KV, Pill, RejectDialog, TONE, UploadDialog, type FormSpec, type ToneKey } from "@/pages/home";

const SST: Record<SStatus, [string, ToneKey]> = {
  Concept: ["Concept", "gray"], Onvolledig: ["Onvolledig", "red"], Geblokkeerd: ["Geblokkeerd", "red"], Gereed: ["Gereed voor vrijgave", "amber"], Vrijgegeven: ["Vrijgegeven", "green"],
};
const TABS: [STab, string][] = [["alg", "Algemeen"], ["lines", "Regels & herkomst"], ["route", "Route"], ["docs", "Documenten"], ["ctl", "Controles & vrijgave"]];
const TAB_LONG: Record<STab, string> = { alg: "Algemeen", lines: "Regels & herkomst", route: "Route", docs: "Documenten", ctl: "Controles, risico & pack" };

type Upd = (fn: (x: Data) => Data, action?: string) => Promise<boolean>;

function useLoaded(render: (d: Data, state: SaveState, update: Upd) => ReactNode) {
  const { query, data, state, update } = useRecords();
  if (query.isPending) return <div id="werkgebied" tabIndex={-1} className="p-6"><LoadingState /></div>;
  if (query.isError || !data) {
    return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <ConnectorErrorState error={query.error} connector="SharePoint" action={<Button variant="outline" onClick={() => void query.refetch()}>Opnieuw proberen</Button>} />
      </div>
    );
  }
  return render(data, state, update);
}

const SaveBanner = ({ state }: { state: SaveState }) => (
  <>
    {state === "failed" && <p role="alert" className={cn("rounded-md border p-2 text-sm", TONE.red)}>Je laatste wijziging kon niet volledig in SharePoint worden opgeslagen. De gegevens zijn opnieuw geladen; controleer de wijziging en probeer het opnieuw.</p>}
    {state === "saving" && <p className="text-xs text-muted-foreground" aria-hidden="true">Wijzigingen opslaan…</p>}
  </>
);
const Warn = ({ children, role }: { children: ReactNode; role?: "alert" }) => (
  <p role={role} className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", TONE.amber)}><AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" /><span>{children}</span></p>
);
const LOCK_MSG = "Zending is vrijgegeven: trek eerst de vrijgave in";
/** Toont bij een uitgeschakelde knop waarom die uitstaat (zoals de tooltip in de mockup). */
function Tip({ why, children }: { why: string; children: ReactNode }) {
  return why ? <span title={why} className="inline-flex">{children}</span> : <>{children}</>;
}

function Card({ title, id, action, sub, children, className }: { title: ReactNode; id: string; action?: ReactNode; sub?: ReactNode; children: ReactNode; className?: string }) {
  return (
    <section aria-labelledby={id} className={cn("rounded-lg border bg-card p-4", className)}>
      <div className="mb-3 flex flex-wrap items-start gap-2">
        <div className="min-w-0 flex-1"><h2 id={id} className="font-semibold">{title}</h2>{sub && <p className="text-sm text-muted-foreground">{sub}</p>}</div>
        {action}
      </div>
      {children}
    </section>
  );
}

/* ---------- shipment form (shared by list + dossier) ---------- */
function shipForm(d: Data, sh: Shipment | null, save: (v: Record<string, string>) => void): FormSpec {
  const sups = d.suppliers.filter((s) => s.id === sh?.sup || qualify(d, s.id).st === "Goedgekeurd");
  return {
    title: sh ? `Zending wijzigen · ${sh.id}` : "Nieuwe zending",
    intro: "Alleen goedgekeurde leveranciers zijn te kiezen. Lege velden zijn toegestaan, maar leveren een open punt op.",
    submitLabel: sh ? "Opslaan" : "Aanmaken",
    fields: [
      { k: "sup", l: "Leverancier", type: "select", req: true, full: true, opts: [["", "— kies een goedgekeurde leverancier —"], ...sups.map((s) => [s.id, `${s.name} (${s.id})`] as [string, string])] },
      { k: "ref", l: "Referentie leverancier", req: true, hint: "Bijvoorbeeld BDC-2027-004." },
      { k: "country", l: "Land van herkomst", type: "select", opts: [["", "— gelijk aan land leverancier —"], ...d.countries.filter((c) => c.active || c.id === sh?.country).map((c) => [c.id, c.name] as [string, string])] },
      { k: "etd", l: "Verwachte vertrekdatum", type: "date" }, { k: "eta", l: "Verwachte aankomstdatum", type: "date" },
      { k: "pol", l: "Haven/plaats van laden" }, { k: "pod", l: "Haven/plaats van aankomst" },
      { k: "mode", l: "Transportwijze", type: "select", req: true, opts: MODES.map((m) => [m, m] as [string, string]) }, { k: "vessel", l: "Schip / vervoerder" },
    ],
    init: sh ? { ...sh } as unknown as Record<string, string> : { sup: "", country: "", mode: "Zee" },
    validate: (v) => valShip(d, v, sh),
    save,
  };
}
const toShip = (d: Data, id: string, v: Record<string, string>): Shipment => ({
  id, sup: v.sup, ref: v.ref, country: v.country || (d.suppliers.find((s) => s.id === v.sup)?.country ?? ""), etd: v.etd ?? "", eta: v.eta ?? "",
  pol: v.pol ?? "", pod: v.pod ?? "", mode: v.mode, vessel: v.vessel ?? "",
});

/* ================= list ================= */
export function ZendingenPage() {
  return useLoaded((d, state, update) => <ShipList d={d} state={state} update={update} />);
}

function ShipList({ d, state, update }: { d: Data; state: SaveState; update: Upd }) {
  const nav = useNavigate();
  const me = useMe(d);
  const [fs, setFs] = useState<SStatus | "">("");
  const [q, setQ] = useState("");
  const [sup, setSup] = useState("");
  const [form, setForm] = useState<FormSpec | null>(null);
  const [msg, setMsg] = useState("");
  const rows = useMemo(() => d.shipments.map((s) => ({ s, r: shipCheck(d, s.id) })), [d]);
  const cnt = (k: SStatus) => rows.filter((x) => x.r.st === k).length;
  const ql = q.trim().toLowerCase();
  const list = rows.filter((x) => (!fs || x.r.st === fs) && (!sup || x.s.sup === sup) && (!ql || [x.s.id, x.s.ref, d.suppliers.find((s) => s.id === x.s.sup)?.name ?? ""].join(" ").toLowerCase().includes(ql)));
  const sups = [...new Set(d.shipments.map((s) => s.sup))].map((id) => d.suppliers.find((s) => s.id === id)).filter((s): s is NonNullable<typeof s> => !!s);
  const can = ucan(d, me, "ship.create");

  const newShip = () => {
    if (!d.suppliers.some((s) => qualify(d, s.id).st === "Goedgekeurd")) { setMsg("Er is nog geen goedgekeurde leverancier. Keur eerst een leverancier goed."); return; }
    setMsg("");
    setForm(shipForm(d, null, (v) => {
      const id = nid("SHP-", d.shipments);
      void update((x) => ({ ...x, shipments: [...x.shipments, toShip(d, id, v)] }), "Zending aanmaken").then((ok) => { if (ok) nav(`/zendingen/${id}?tab=lines`); });
    }));
  };

  const kpi = (k: SStatus | "", l: string, n: number) => (
    <button type="button" aria-pressed={fs === k} onClick={() => setFs(fs === k ? "" : k)}
      className={cn("flex min-w-36 flex-1 flex-col items-start rounded-lg border bg-card px-3 py-2 text-left hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", fs === k && "ring-2 ring-primary")}>
      <span className="text-xs text-muted-foreground">{l}</span><span className="text-2xl font-semibold">{n}</span>
    </button>
  );

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-7xl flex-col gap-4 p-4 outline-none lg:p-6">
      <SaveBanner state={state} />
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Zendingen</h1>
          <p className="max-w-2xl text-sm text-muted-foreground">Due diligence per zending: herkomst tot op kapvak, route, documenten, EUDR-controles en vrijgave volgens het vier-ogenprincipe.</p>
        </div>
        <div className="flex flex-wrap items-end gap-3">
          <Tip why={can ? "" : `Geen recht: ${PERM_LABEL["ship.create"]}`}><Button data-tour="new-ship" disabled={!can} onClick={newShip}><Plus aria-hidden="true" />Nieuwe zending</Button></Tip>
        </div>
      </div>
      {!can && <Warn>Je rol heeft niet het recht “Zending aanmaken”.</Warn>}
      {msg && <Warn role="alert">{msg}</Warn>}

      <div className="flex flex-wrap gap-2" role="group" aria-label="Filter op status" data-tour="ship-kpi">
        {kpi("", "Totaal", rows.length)}{kpi("Onvolledig", "Onvolledig", cnt("Onvolledig"))}{kpi("Geblokkeerd", "Geblokkeerd", cnt("Geblokkeerd"))}
        {kpi("Gereed", "Gereed voor vrijgave", cnt("Gereed"))}{kpi("Vrijgegeven", "Vrijgegeven", cnt("Vrijgegeven"))}
      </div>

      <section aria-labelledby="h-zl" className="rounded-lg border bg-card">
        <h2 id="h-zl" className="sr-only">Lijst van zendingen</h2>
        <div className="flex flex-wrap items-end gap-3 border-b p-3">
          <div className="relative min-w-64 flex-1">
            <Search className="pointer-events-none absolute left-2.5 top-2.5 size-4 text-muted-foreground" aria-hidden="true" />
            <Input type="search" aria-label="Zoeken in zendingen" placeholder="Zoek op zending, referentie of leverancier…" className="pl-8" value={q} onChange={(e) => setQ(e.target.value)} />
          </div>
          <NativeSelect aria-label="Leverancier" value={sup} onChange={(e) => setSup(e.target.value)}>
            <NativeSelectOption value="">Alle leveranciers</NativeSelectOption>
            {sups.map((s) => <NativeSelectOption key={s.id} value={s.id}>{s.name}</NativeSelectOption>)}
          </NativeSelect>
          {fs && <Button size="sm" variant="outline" onClick={() => setFs("")}>Filter wissen: {SST[fs][0]}<X aria-hidden="true" /></Button>}
        </div>
        <div className="overflow-x-auto p-2">
          <Table>
            <TableCaption className="sr-only">Zendingen{fs ? `, gefilterd op ${SST[fs][0]}` : ""}</TableCaption>
            <TableHeader><TableRow>{["Zending", "Leverancier", "Herkomst", "Vertrek → aankomst", "Volume", "Status", "Open punten"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}<TableHead scope="col"><span className="sr-only">Openen</span></TableHead></TableRow></TableHeader>
            <TableBody>
              {list.map(({ s, r }) => (
                <TableRow key={s.id} className="cursor-pointer" onClick={(e) => { if (!(e.target as HTMLElement).closest("a,button")) nav(`/zendingen/${s.id}`); }}>
                  <TableHead scope="row"><span className="font-semibold">{s.id}</span><span className="block text-xs font-normal text-muted-foreground">{s.ref || "—"}</span>{s.test && <Pill tone="gray">Testdata</Pill>}</TableHead>
                  <TableCell>{d.suppliers.find((x) => x.id === s.sup)?.name ?? s.sup}</TableCell>
                  <TableCell>{cName(d, s.country)}</TableCell>
                  <TableCell className="whitespace-nowrap">{fmt(s.etd)} → {fmt(s.eta)}</TableCell>
                  <TableCell className="whitespace-nowrap">{fmtN(shipVol(d, s.id))} m³</TableCell>
                  <TableCell><Pill tone={SST[r.st][1]}>{SST[r.st][0]}</Pill></TableCell>
                  <TableCell className="font-semibold">{r.I.length}</TableCell>
                  <TableCell className="text-right"><Link to={`/zendingen/${s.id}`} className="whitespace-nowrap font-medium text-primary underline-offset-2 hover:underline">Openen<span className="sr-only"> zending {s.id}</span> →</Link></TableCell>
                </TableRow>
              ))}
              {!list.length && <TableRow><TableCell colSpan={8} className="py-8 text-center text-muted-foreground">Geen zendingen gevonden.<div className="mt-3"><Button size="sm" disabled={!can} onClick={newShip}><Plus aria-hidden="true" />Nieuwe zending aanmaken</Button></div></TableCell></TableRow>}
            </TableBody>
          </Table>
        </div>
      </section>
      <FormDialog spec={form} onClose={() => setForm(null)} />
    </div>
  );
}

/* ================= dossier ================= */
export function ZendingPage() {
  const { id = "" } = useParams();
  return useLoaded((d, state, update) => {
    const sh = d.shipments.find((x) => x.id === id);
    if (!sh) return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <p className="mb-3">Zending {id} bestaat niet (meer).</p>
        <Button asChild variant="outline"><Link to="/zendingen"><ArrowLeft aria-hidden="true" />Naar zendingen</Link></Button>
      </div>
    );
    return <Dossier key={sh.id} d={d} sh={sh} state={state} update={update} />;
  });
}

function Dossier({ d, sh, state, update }: { d: Data; sh: Shipment; state: SaveState; update: Upd }) {
  const confirm = useConfirm();
  const me = useMe(d);
  const initTab = (new URLSearchParams(window.location.search).get("tab") as STab) || "alg";
  const [tab, setTab] = useState<STab>(TABS.some(([k]) => k === initTab) ? initTab : "alg");
  const [form, setForm] = useState<FormSpec | null>(null);
  const [upload, setUpload] = useState<{ req: string; ent: string } | null>(null);
  const [reject, setReject] = useState<string | null>(null);
  const [notice, setNotice] = useState("");
  const [live, setLive] = useState({ n: 0, m: "" });
  const tabRef = useRef<HTMLDivElement>(null);

  const r = useMemo(() => shipCheck(d, sh.id), [d, sh.id]);
  const s = d.suppliers.find((x) => x.id === sh.sup);
  const locked = !!r.rel;
  const has = (p: Perm) => ucan(d, me, p);
  const may = (p: Perm) => has(p) && !locked;
  const why = (p: Perm, lock = true) => (lock && locked ? LOCK_MSG : !has(p) ? `Geen recht: ${PERM_LABEL[p]}` : "");
  const commit = (m: string, fn: (x: Data) => Data) => { void update(fn, m).then((ok) => { if (ok) setLive((o) => ({ n: o.n + 1, m })); }); };
  const by = (t: STab) => r.I.filter((i) => i.tab === t).length;
  const go = (t: STab) => { setTab(t); setNotice(""); requestAnimationFrame(() => tabRef.current?.focus()); };

  /* ----- actions ----- */
  const editShip = () => setForm(shipForm(d, sh, (v) => commit("Zending opgeslagen.", (x) => ({ ...x, shipments: x.shipments.map((y) => (y.id === sh.id ? { ...y, ...toShip(d, sh.id, v) } : y)) }))));
  const lineForm = (lid: string | null) => {
    const l = lid ? d.shipLines.find((x) => x.id === lid) ?? null : null;
    const sps = supSpecies(d, sh.sup);
    if (l && !sps.some((w) => w.id === l.sp)) { const w = d.species.find((x) => x.id === l.sp); if (w) sps.unshift(w); }
    if (!l && !sps.length) { setNotice("De leverancier heeft geen kapvakken met actieve houtsoorten."); return; }
    setNotice("");
    setForm({
      title: l ? `Zendingregel wijzigen · ${l.id}` : "Zendingregel toevoegen", intro: "Alleen actieve houtsoorten die voorkomen in een kapvak van deze leverancier.",
      fields: [
        { k: "sp", l: "Houtsoort", type: "select", req: true, full: true, opts: [["", "— kies houtsoort —"], ...sps.map((w) => [w.id, `${w.trade} — ${w.sci} (CN ${w.cn || "—"})`] as [string, string])] },
        { k: "vol", l: "Volume (m³)", type: "number", req: true },
      ],
      init: l ? { sp: l.sp, vol: String(l.vol) } : { sp: "" },
      validate: (v) => valLine(d, v, sh.id, l),
      save: (v) => {
        const rec = { id: l?.id ?? nid("SHL-", d.shipLines), ship: sh.id, sp: v.sp, vol: r3(num(v.vol)) };
        commit(l ? "Regel opgeslagen." : "Regel toegevoegd: wijs nu het volume toe aan een kapvak.", (x) => ({ ...x, shipLines: l ? x.shipLines.map((y) => (y.id === l.id ? rec : y)) : [...x.shipLines, rec] }));
      },
    });
  };
  const delLine = async (lid: string, label: string) => {
    if (!(await confirm({ title: `Regel ${label} verwijderen?`, description: "De regel en de bijbehorende toewijzingen worden verwijderd.", confirmLabel: "Verwijderen", destructive: true }))) return;
    tabRef.current?.focus();
    commit("Regel verwijderd.", (x) => ({ ...x, allocs: x.allocs.filter((a) => a.line !== lid), shipLines: x.shipLines.filter((y) => y.id !== lid) }));
  };
  const allocForm = (lid: string) => {
    const l = d.shipLines.find((x) => x.id === lid); if (!l) return;
    const rest = r3(l.vol - allocSum(d, l.id));
    if (rest <= 0) { setNotice("Deze regel is al volledig toegewezen."); return; }
    const ar = supAreas(d, sh.sup, l.sp).filter((x) => !allocsOf(d, l.id).some((a) => a.area === x.a.id));
    if (!ar.length) { setNotice("Geen (andere) kapvakken van deze leverancier met deze houtsoort."); return; }
    setNotice("");
    const w = d.species.find((x) => x.id === l.sp);
    setForm({
      title: `Volume toewijzen · ${w?.trade ?? l.sp}`, intro: "Alleen kapvakken van deze leverancier waarin deze houtsoort voorkomt.", submitLabel: "Toewijzen",
      fields: [
        { k: "area", l: "Kapvak", type: "select", req: true, full: true, opts: [["", "— kies kapvak —"], ...ar.map((x) => {
          const ok = !sh.etd || (x.o.from <= sh.etd && x.o.to >= sh.etd);
          return [x.a.id, `${x.a.code}${x.a.aac ? " · " + x.a.aac : ""} — ${x.c.no} · ${x.o.year}${ok ? "" : " (niet geldig op vertrekdatum)"}`] as [string, string];
        })] },
        { k: "vol", l: `Volume (m³, max. ${fmtN(rest)})`, type: "number", req: true },
      ],
      init: { area: "", vol: String(rest) },
      validate: (v) => {
        if (!v.area) return "Kies een kapvak.";
        const n = r3(num(v.vol));
        if (!(n > 0)) return "Volume moet groter zijn dan 0.";
        if (n > rest) return `Maximaal ${fmtN(rest)} m³ beschikbaar op deze regel.`;
      },
      save: (v) => {
        const n = r3(num(v.vol));
        commit(`${fmtN(n)} m³ toegewezen aan ${d.areas.find((a) => a.id === v.area)?.code ?? ""}.`, (x) => ({ ...x, allocs: [...x.allocs, { id: nid("ALC-", x.allocs), line: l.id, area: v.area, vol: n }] }));
      },
    });
  };
  const delAlloc = (aid: string) => { tabRef.current?.focus(); commit("Toewijzing verwijderd.", (x) => ({ ...x, allocs: x.allocs.filter((a) => a.id !== aid) })); };
  const addRoute = (pid: string) => commit("Partner toegevoegd aan de route.", (x) => (x.routes.some((y) => y.ship === sh.id && y.partner === pid) ? x : { ...x, routes: [...x.routes, { id: nid("RTE-", x.routes), ship: sh.id, partner: pid, seq: routeOf(x, sh.id).length + 1 }] }));
  const delRoute = (rid: string) => { tabRef.current?.focus(); commit("Partner uit de route verwijderd.", (x) => ({ ...x, routes: renumber(x.routes.filter((y) => y.id !== rid), sh.id) })); };
  const ctlForm = (k: string, l: string) => {
    const x = d.controls.find((y) => y.ship === sh.id && y.type === k);
    setForm({
      title: `Controle beoordelen · ${l}`,
      fields: [
        { k: "result", l: "Resultaat", type: "select", req: true, full: true, opts: [["", "— kies resultaat —"], ["OK", "OK — geen of verwaarloosbaar risico"], ["Issue", "Issue — risico vastgesteld"]] },
        { k: "note", l: "Onderbouwing", type: "area", req: true, full: true },
      ],
      init: x ? { result: x.result, note: x.note } : { result: "" },
      validate: (v) => { if (v.result !== "OK" && v.result !== "Issue") return "Kies een resultaat."; if (!v.note || v.note.length < 10) return "Onderbouwing is verplicht (minimaal 10 tekens)."; },
      save: (v) => {
        const rec = { result: v.result as "OK" | "Issue", note: v.note, by: me.name, on: TODAY };
        commit(v.result === "Issue" ? `Controle ${l} op Issue gezet: de zending is geblokkeerd. Leg een risico-issue vast.` : `Controle ${l} beoordeeld.`, (z) => ({
          ...z, controls: x ? z.controls.map((y) => (y.id === x.id ? { ...y, ...rec } : y)) : [...z.controls, { id: nid("CTL-", z.controls), ship: sh.id, type: k, ...rec }],
        }));
      },
    });
  };
  const riskForm = () => setForm({
    title: "Risico-issue vastleggen", submitLabel: "Vastleggen",
    fields: [
      { k: "title", l: "Omschrijving risico", req: true, full: true },
      { k: "ctl", l: "Gerelateerde controle", type: "select", opts: [["", "—"], ...CTL.map(([k, l]) => [k, l] as [string, string])] },
      { k: "desc", l: "Toelichting", type: "area", full: true },
    ],
    init: { ctl: "" },
    validate: (v) => { if (!v.title || v.title.length < 5) return "Omschrijving is verplicht (minimaal 5 tekens)."; if (v.title.length > 120) return "Omschrijving is maximaal 120 tekens."; },
    save: (v) => commit("Risico-issue vastgelegd: de zending is geblokkeerd tot het issue is gesloten.", (x) => ({
      ...x, risks: [...x.risks, { id: nid("RSK-", x.risks), ship: sh.id, title: v.title, ctl: v.ctl ?? "", desc: v.desc ?? "", status: "Open", by: me.name, on: TODAY, measure: "", closeNote: "", closedBy: "", closedOn: "" }],
    })),
  });
  const riskClose = (rid: string) => {
    const x = d.risks.find((y) => y.id === rid); if (!x) return;
    setForm({
      title: `Risico-issue sluiten · ${x.id}`, intro: x.title, submitLabel: "Sluiten",
      fields: [{ k: "measure", l: "Genomen maatregel", type: "area", req: true, full: true }, { k: "closeNote", l: "Onderbouwing: het risico is nu verwaarloosbaar", type: "area", req: true, full: true }],
      init: {},
      validate: (v) => { if (!v.measure || v.measure.length < 5 || !v.closeNote || v.closeNote.length < 10) return "Maatregel (min. 5 tekens) en onderbouwing (min. 10 tekens) zijn verplicht."; },
      save: (v) => commit("Risico-issue gesloten.", (z) => ({ ...z, risks: z.risks.map((y) => (y.id === rid ? { ...y, measure: v.measure, closeNote: v.closeNote, status: "Gesloten", closedBy: me.name, closedOn: TODAY } : y)) })),
    });
  };
  const freeze = () => {
    if (r.pre) { setNotice(`Bevriezen kan pas als er geen andere open punten zijn (${r.pre}).`); return; }
    setNotice("");
    commit(`Evidence pack bevroren met ${r.cd.length} documenten.`, (x) => ({ ...x, packs: [...x.packs, { id: nid("EVP-", x.packs), ship: sh.id, on: TODAY, by: me.name, items: r.cd }] }));
  };
  const release = (prepId: string, note: string) => {
    const pu = d.users.find((x) => x.id === prepId);
    const dg = ddsGap(sh);
    if (dg) return `Vrijgeven niet mogelijk: ${dg}. Leg de DDS-gegevens uit TRACES vast in de sectie DDS.`;
    if (r.I.length) return `Vrijgeven niet mogelijk: er zijn nog ${r.I.length} open punten.`;
    if (!pu) return "Kies wie de zending heeft voorbereid.";
    if (pu.id === me.id) return "Vier-ogenprincipe: voorbereider en vrijgever moeten verschillen.";
    if (!ucan(d, pu, "ship.edit")) return `${pu.name} heeft niet het recht “Zending wijzigen”.`;
    if (note.length > 200) return "Opmerking is maximaal 200 tekens.";
    commit(`Zending ${sh.id} vrijgegeven door ${me.name}.`, (x) => ({
      ...x, releases: [...x.releases.map((y) => (y.ship === sh.id ? { ...y, current: false } : y)), { id: nid("REL-", x.releases), ship: sh.id, prep: pu.name, appr: me.name, on: TODAY, current: true, pack: r.pk?.id ?? "", note }],
    }));
    return "";
  };
  const ddsForm = () => { if (!may("ship.dds")) return; setForm({
    title: `DDS vastleggen · ${sh.id}`, submitLabel: "Vastleggen",
    intro: "Neem de gegevens over uit TRACES nadat de due diligence statement (DDS) is ingediend. Zonder geldige DDS kan de zending niet worden vrijgegeven.",
    fields: [
      { k: "ddsRef", l: "Referentienummer (TRACES)", req: true, hint: "Bijv. 25NLABCDEF1234" },
      { k: "ddsVer", l: "Verificatienummer (TRACES)", req: true, hint: "Bijv. KLMN8PQR" },
      { k: "ddsOn", l: "Datum ingediend", type: "date", req: true },
      { k: "ddsSt", l: "Status in TRACES", type: "select", req: true, opts: [["", "— kies status —"], ...DDS_ST] },
      { k: "ddsNote", l: "Opmerking", type: "area", full: true },
    ],
    init: { ddsRef: sh.ddsRef ?? "", ddsVer: sh.ddsVer ?? "", ddsOn: sh.ddsOn || TODAY, ddsSt: sh.ddsSt || "Ingediend", ddsNote: sh.ddsNote ?? "" },
    validate: valDds,
    save: (v) => commit("DDS-gegevens vastgelegd.", (x) => ({
      ...x, shipments: x.shipments.map((y) => (y.id === sh.id ? { ...y, ddsRef: v.ddsRef.trim().toUpperCase(), ddsVer: v.ddsVer.trim().toUpperCase(), ddsOn: v.ddsOn, ddsSt: v.ddsSt, ddsNote: (v.ddsNote ?? "").trim(), ddsBy: me.name, ddsAt: TODAY } : y)),
    })),
  }); };
  const revoke = async () => {
    if (!(await confirm({ title: "Vrijgave intrekken?", description: "De zending kan daarna weer worden gewijzigd en moet opnieuw worden vrijgegeven.", confirmLabel: "Intrekken", destructive: true }))) return;
    commit("Vrijgave ingetrokken.", (x) => ({ ...x, releases: x.releases.map((y) => (y.ship === sh.id ? { ...y, current: false } : y)) }));
  };
  const docCan = (p: Perm) => may(p);

  const tabBody = {
    alg: <TabAlg d={d} sh={sh} r={r} canEdit={may("ship.edit")} editWhy={why("ship.edit")} onEdit={editShip} />,
    lines: <TabLines d={d} sh={sh} canEdit={may("ship.edit")} editWhy={why("ship.edit")} onAddLine={() => lineForm(null)} onEditLine={lineForm} onDelLine={delLine} onAlloc={allocForm} onDelAlloc={delAlloc} />,
    route: <TabRoute d={d} sh={sh} canEdit={may("ship.edit")} editWhy={why("ship.edit")} onAdd={addRoute} onDel={delRoute} />,
    docs: (
      <div className="flex flex-col gap-4">
        <Card id="h-zdoc" title="Zendingdocumenten" sub="Afgeleid uit Stamdata › Documentvereisten (scope Zending).">
          <DocsBlock d={d} scope="Zending" ent={sh.id} country={sh.country} role="" can={docCan} onUpload={(req, ent) => setUpload({ req, ent })}
            onOk={(id) => commit("Document goedgekeurd.", (x) => ({ ...x, docs: x.docs.map((y) => (y.id === id ? { ...y, status: "Goedgekeurd", by: me.name, reason: "" } : y)) }))} onReject={setReject} />
        </Card>
        <Card id="h-cdoc" title={<>Documenten uit de bronketen <span className="text-sm font-normal text-muted-foreground">· {r.cd.length}</span></>}
          sub="Goedgekeurde documenten van leverancier, routepartners, gebruikte concessies, kapvakken en de zending zelf. Deze gaan mee in het evidence pack.">
          {r.cd.length ? <PackTable items={r.cd} caption="Documenten uit de bronketen" /> : <p className="text-sm text-muted-foreground">Nog geen goedgekeurde documenten in de bronketen.</p>}
        </Card>
      </div>
    ),
    ctl: <TabCtl d={d} sh={sh} r={r} me={me} has={has} locked={locked} why={why} onGoto={go} onCtl={ctlForm} onRisk={riskForm} onRiskClose={riskClose} onFreeze={freeze} onDds={ddsForm} onRelease={release} onRevoke={() => void revoke()} />,
  }[tab];

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-7xl flex-col gap-4 p-4 outline-none lg:p-6">
      <SaveBanner state={state} />
      <nav aria-label="Kruimelpad" className="text-sm"><Link to="/zendingen" className="text-primary underline-offset-2 hover:underline">Zendingen</Link> › {sh.id}{sh.ref ? ` · ${sh.ref}` : ""}</nav>
      <div className="flex flex-wrap items-start justify-between gap-3 rounded-lg border bg-card p-4">
        <div className="min-w-0">
          <h1 className="flex flex-wrap items-center gap-2 text-2xl font-semibold tracking-tight">{sh.id}{sh.ref ? ` · ${sh.ref}` : ""}<Pill tone={SST[r.st][1]}>{SST[r.st][0]}</Pill>{sh.test && <Pill tone="gray">Testdata</Pill>}</h1>
          <p className="text-sm text-muted-foreground">{s?.name ?? "—"} · herkomst {cName(d, sh.country)}{sh.mode ? ` · ${sh.mode}` : ""}{sh.vessel ? ` · ${sh.vessel}` : ""}</p>
          <dl className="mt-2 flex flex-wrap gap-x-6 gap-y-1 text-sm">
            <div><dt className="inline text-muted-foreground">Open punten: </dt><dd className="inline font-semibold">{r.I.length}</dd></div>
            <div><dt className="inline text-muted-foreground">Vertrek: </dt><dd className="inline font-semibold">{fmt(sh.etd)}</dd></div>
            <div><dt className="inline text-muted-foreground">Volume: </dt><dd className="inline font-semibold">{fmtN(shipVol(d, sh.id))} m³</dd></div>
          </dl>
        </div>
      </div>
      {r.rel && (
        <p className={cn("flex items-start gap-2 rounded-md border p-3 text-sm", TONE.green)}>
          <Lock className="mt-0.5 size-4 shrink-0" aria-hidden="true" />
          <span><b>Vrijgegeven op {fmt(r.rel.on)} door {r.rel.appr}.</b> De zending is vergrendeld. Wijzigen kan pas na het intrekken van de vrijgave (tab Controles & vrijgave).
            {r.I.length ? ` Let op: sinds de vrijgave zijn er ${r.I.length} afwijking(en) in de onderliggende gegevens ontstaan.` : ""}</span>
        </p>
      )}
      {notice && <Warn role="alert">{notice}</Warn>}

      <div role="tablist" aria-label="Onderdelen van de zending" className="grid gap-2 sm:grid-cols-5">
        {TABS.map(([k, l], i) => {
          const n = by(k), done = k === "ctl" ? r.st === "Vrijgegeven" : !n;
          return (
            <button key={k} type="button" role="tab" id={`tab-${k}`} aria-selected={tab === k} aria-controls="tabpanel" onClick={() => go(k)}
              className={cn("flex items-center gap-2 rounded-lg border bg-card p-2 text-left text-sm hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", tab === k && "ring-2 ring-primary")}>
              <span className={cn("grid size-7 shrink-0 place-items-center rounded-full text-xs font-semibold", done ? "bg-emerald-600 text-white" : n ? "bg-red-600 text-white" : "bg-muted")} aria-hidden="true">{done ? "✓" : n || i + 1}</span>
              <span className="min-w-0"><span className="block font-medium">{l}</span><span className="block text-xs text-muted-foreground">{k === "ctl" ? SST[r.st][0] : n ? `${n} open` : "Compleet"}</span></span>
            </button>
          );
        })}
      </div>

      <div id="tabpanel" role="tabpanel" aria-labelledby={`tab-${tab}`} ref={tabRef} tabIndex={-1} className="flex flex-col gap-4 outline-none">
        {locked && tab !== "ctl" && <p className="text-sm text-muted-foreground">De zending is vrijgegeven; alleen inzien.</p>}
        {tabBody}
        {tab !== "ctl" && <IssueList items={r.I.filter((i) => i.tab === tab)} />}
      </div>

      <FormDialog spec={form} onClose={() => setForm(null)} />
      <UploadDialog d={d} target={upload} onClose={() => setUpload(null)} onSave={(file, no, validTo, fileId) => {
        const t = upload!;
        commit("Document geüpload, klaar voor beoordeling.", (x) => ({ ...x, docs: [...x.docs, { id: nid("DOC-", x.docs), req: t.req, ent: t.ent, file, no, validTo, status: "Geüpload", by: "", reason: "", fileId }] }));
      }} />
      <RejectDialog open={!!reject} onClose={() => setReject(null)} onSave={(reason) => {
        const id = reject!;
        commit("Document afgekeurd.", (x) => ({ ...x, docs: x.docs.map((y) => (y.id === id ? { ...y, status: "Afgekeurd", by: me.name, reason } : y)) }));
      }} />
      <LiveStatus>{live.n ? `${live.m} Wijziging ${live.n} opgeslagen.` : ""}</LiveStatus>
    </div>
  );
}

function IssueList({ items }: { items: ShipResult["I"] }) {
  if (!items.length) return null;
  return (
    <Card id="h-iss" title={<>Open punten in dit onderdeel <span className="text-sm font-normal text-muted-foreground">· {items.length}</span></>}>
      <ul className="flex flex-col gap-2">
        {items.map((z, i) => (
          <li key={i} className={cn("rounded-md border p-2 text-sm", z.block ? TONE.red : TONE.amber)}><b>{z.m}</b>{z.sub && <span className="block text-xs">{z.sub}</span>}</li>
        ))}
      </ul>
    </Card>
  );
}

function PackTable({ items, caption }: { items: ShipResult["cd"]; caption: string }) {
  return (
    <div className="overflow-x-auto">
      <Table>
        <TableCaption className="sr-only">{caption}</TableCaption>
        <TableHeader><TableRow><TableHead scope="col">Herkomst</TableHead><TableHead scope="col">Document</TableHead><TableHead scope="col">Bestand</TableHead><TableHead scope="col">Geldig tot</TableHead></TableRow></TableHeader>
        <TableBody>{items.map((x) => <TableRow key={x.doc + x.label}><TableCell>{x.label}</TableCell><TableHead scope="row" className="font-medium">{x.req}</TableHead><TableCell>{x.file}</TableCell><TableCell>{x.validTo ? fmt(x.validTo) : "—"}</TableCell></TableRow>)}</TableBody>
      </Table>
    </div>
  );
}

/* ---------- tab: algemeen ---------- */
function TabAlg({ d, sh, r, canEdit, editWhy, onEdit }: { d: Data; sh: Shipment; r: ShipResult; canEdit: boolean; editWhy: string; onEdit: () => void }) {
  const s = d.suppliers.find((x) => x.id === sh.sup);
  return (
    <div className="grid gap-4 lg:grid-cols-2">
      <Card id="h-zg" title="Zendinggegevens" action={<Tip why={editWhy}><Button size="sm" variant="outline" disabled={!canEdit} onClick={onEdit}><Pencil aria-hidden="true" />Wijzigen</Button></Tip>}>
        <KV items={[["Leverancier", s?.name ?? "—"], ["Land van herkomst", sh.country ? cName(d, sh.country) : "—"], ["Referentie leverancier", sh.ref || "—"], ["Transportwijze", sh.mode || "—"],
          ["Verwachte vertrekdatum", fmt(sh.etd)], ["Verwachte aankomstdatum", fmt(sh.eta)], ["Haven/plaats van laden", sh.pol || "—"], ["Haven/plaats van aankomst", sh.pod || "—"], ["Schip / vervoerder", sh.vessel || "—"]]} />
      </Card>
      <Card id="h-lq" title={<span className="flex items-center gap-2">Leverancierskwalificatie {r.qst && <Pill tone={r.qst === "Goedgekeurd" ? "green" : r.qst === "Gereed" ? "blue" : r.qst === "Concept" ? "gray" : "red"}>{r.qst}</Pill>}</span>}>
        {s ? (
          <>
            <KV items={[["Leverancier", `${s.name} (${s.id})`], ["Goedgekeurd tot", r.qst === "Goedgekeurd" && r.qTo ? fmt(r.qTo) : "—"]]} />
            <p className="mt-2 text-sm text-muted-foreground">De leverancier moet goedgekeurd zijn en de goedkeuring moet geldig zijn op de vertrekdatum. De vertrekdatum is ook de peildatum voor de geldigheid van de bronnen.</p>
            <Button asChild size="sm" variant="outline" className="mt-3"><Link to={`/leveranciers/${s.id}`}>Leveranciersdossier openen<ArrowRight aria-hidden="true" /></Link></Button>
          </>
        ) : <p className="text-sm text-muted-foreground">Geen leverancier gekoppeld.</p>}
      </Card>
    </div>
  );
}

/* ---------- tab: regels & herkomst ---------- */
function TabLines(p: { d: Data; sh: Shipment; canEdit: boolean; editWhy: string; onAddLine: () => void; onEditLine: (id: string) => void; onDelLine: (id: string, label: string) => void; onAlloc: (id: string) => void; onDelAlloc: (id: string) => void }) {
  const { d, sh, canEdit, editWhy } = p;
  const ls = linesOf(d, sh.id);
  return (
    <Card id="h-lines" title="Zendingregels & herkomst" sub={`Wijs per regel het volume toe aan één of meer kapvakken van de leverancier. Peildatum: vertrekdatum ${fmt(sh.etd)}.`}
      action={<Tip why={editWhy}><Button size="sm" disabled={!canEdit} onClick={p.onAddLine}><Plus aria-hidden="true" />Regel</Button></Tip>}>
      {!ls.length && <p className="py-4 text-center text-sm text-muted-foreground">Nog geen zendingregels. Voeg een houtsoort met volume toe en wijs het volume toe aan kapvakken.</p>}
      <ul className="flex flex-col gap-3">
        {ls.map((l) => {
          const w = d.species.find((x) => x.id === l.sp);
          const al = allocsOf(d, l.id), sum = allocSum(d, l.id), ov = sum > r3(l.vol);
          const pct = l.vol > 0 ? Math.min(100, Math.round((sum / l.vol) * 100)) : 0;
          const label = w?.trade ?? l.sp;
          return (
            <li key={l.id} className="rounded-md border p-3">
              <div className="flex flex-wrap items-center gap-3">
                <div className="min-w-40">
                  <h3 className="font-semibold">{label} <i className="font-normal text-muted-foreground">{w?.sci}</i></h3>
                  <p className="text-xs text-muted-foreground">CN {w?.cn || "—"} · {l.id}</p>
                </div>
                <div className="min-w-48 flex-1">
                  <p className="text-xs text-muted-foreground">{fmtN(sum)} van {fmtN(l.vol)} m³ toegewezen</p>
                  <div className="mt-1 h-2 rounded-full bg-muted" role="presentation"><div className={cn("h-2 rounded-full", ov ? "bg-red-600" : "bg-primary")} style={{ width: `${pct}%` }} /></div>
                </div>
                {ov ? <Pill tone="red">Te veel toegewezen</Pill> : sum === r3(l.vol) ? <Pill tone="green">Volledig toegewezen</Pill> : <Pill tone="amber">Nog {fmtN(r3(l.vol - sum))} m³</Pill>}
                <div className="flex gap-1">
                  <Tip why={editWhy}><Button size="sm" disabled={!canEdit} onClick={() => p.onAlloc(l.id)}><Plus aria-hidden="true" />Toewijzen<span className="sr-only"> voor {label}</span></Button></Tip>
                  <Tip why={editWhy}><Button size="icon-sm" variant="ghost" disabled={!canEdit} aria-label={`Regel ${label} wijzigen`} onClick={() => p.onEditLine(l.id)}><Pencil aria-hidden="true" /></Button></Tip>
                  <Tip why={editWhy}><Button size="icon-sm" variant="ghost" disabled={!canEdit} aria-label={`Regel ${label} verwijderen`} onClick={() => p.onDelLine(l.id, label)}><Trash2 aria-hidden="true" /></Button></Tip>
                </div>
              </div>
              {al.length ? (
                <div className="mt-2 overflow-x-auto">
                  <Table>
                    <TableCaption className="sr-only">Toewijzingen van {label}</TableCaption>
                    <TableHeader><TableRow>{["Kapvak", "Concessie", "Operationeel jaar", "Volume", "Bron"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}<TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
                    <TableBody>
                      {al.map((a) => {
                        const x = areaCtx(d, a.area);
                        if (!x) return <TableRow key={a.id}><TableCell colSpan={5} className="text-muted-foreground">Onbekend kapvak {a.area}</TableCell><TableCell className="text-right"><Tip why={editWhy}><Button size="icon-sm" variant="ghost" disabled={!canEdit} aria-label="Toewijzing verwijderen" onClick={() => p.onDelAlloc(a.id)}><Trash2 aria-hidden="true" /></Button></Tip></TableCell></TableRow>;
                        const okOp = !sh.etd || (x.o.from <= sh.etd && x.o.to >= sh.etd), okSp = d.areaSpecies.some((y) => y.area === x.a.id && y.sp === l.sp), okSup = !!(x.p && x.p.sup === sh.sup);
                        return (
                          <TableRow key={a.id}>
                            <TableHead scope="row" className="font-medium">{x.a.code}<span className="block text-xs font-normal text-muted-foreground">{x.a.aac}</span></TableHead>
                            <TableCell>{x.c.no}<span className="block text-xs text-muted-foreground">{x.p?.name}</span></TableCell>
                            <TableCell>{x.o.year}{x.o.pao ? ` · ${x.o.pao}` : ""}</TableCell>
                            <TableCell className="whitespace-nowrap">{fmtN(a.vol)} m³</TableCell>
                            <TableCell>{okOp && okSp && okSup ? <Pill tone="green">Geldige bron</Pill> : <Pill tone="red">{!okOp ? "Jaar niet geldig" : !okSp ? "Soort ontbreekt" : "Andere leverancier"}</Pill>}</TableCell>
                            <TableCell className="text-right"><Tip why={editWhy}><Button size="icon-sm" variant="ghost" disabled={!canEdit} aria-label={`Toewijzing ${x.a.code} verwijderen`} onClick={() => p.onDelAlloc(a.id)}><Trash2 aria-hidden="true" /></Button></Tip></TableCell>
                          </TableRow>
                        );
                      })}
                    </TableBody>
                  </Table>
                </div>
              ) : <p className="mt-2 text-sm text-muted-foreground">Nog niet toegewezen aan een kapvak.</p>}
            </li>
          );
        })}
      </ul>
    </Card>
  );
}

/* ---------- tab: route ---------- */
function TabRoute({ d, sh, canEdit, editWhy, onAdd, onDel }: { d: Data; sh: Shipment; canEdit: boolean; editWhy: string; onAdd: (pid: string) => void; onDel: (rid: string) => void }) {
  const rt = routeOf(d, sh.id);
  const qs = sh.sup ? qualify(d, sh.sup) : null;
  const inRoute = new Set(rt.map((x) => x.partner));
  const link = (pid: string | undefined, end: "begin" | "afnemer") => {
    if (!pid) return <span className="text-muted-foreground">{end === "begin" ? "— begin" : `— ${companyName(d)}`}</span>;
    const q = d.partners.find((y) => y.id === pid);
    return <span className={inRoute.has(pid) ? "" : "text-muted-foreground"}>{pLabel(q) || pid}{inRoute.has(pid) ? "" : " (niet in deze route)"}</span>;
  };
  const avail = d.partners.filter((p) => p.sup === sh.sup && !rt.some((x) => x.partner === p.id)).sort((a, b) => a.no.localeCompare(b.no, "nl", { numeric: true }));
  const rps = sortPartners(rt.map((x) => d.partners.find((y) => y.id === x.partner)).filter((p): p is NonNullable<typeof p> => !!p));
  const used = new Set<string>();
  linesOf(d, sh.id).forEach((l) => allocsOf(d, l.id).forEach((a) => { const x = areaCtx(d, a.area); if (x) used.add(x.c.id); }));
  return (
    <div className="flex flex-col gap-4">
      <ChainFlow ariaLabel={`Route naar ${companyName(d)}`} buyer={companyName(d)} supplier={d.suppliers.find((x) => x.id === sh.sup)?.name ?? "Leverancier nog niet gekozen"} nodes={rps.map((p) => ({ id: p.id, no: p.no, label: rName(d, p.role), name: p.name }))} edges={chainEdges(rps)} />
      <div className="grid gap-4 lg:grid-cols-[300px_minmax(0,1fr)]">
        <Card id="h-radd" title="Partner toevoegen">
          {avail.length ? (
            <ul className="flex flex-col gap-1">
              {avail.map((p) => (
                <li key={p.id}>
                  <Tip why={editWhy}><Button variant="outline" className="h-auto w-full justify-start py-2 text-left" disabled={!canEdit} onClick={() => onAdd(p.id)}>
                    <Plus aria-hidden="true" /><span><span className="block">{p.name}</span><span className="block text-xs font-normal text-muted-foreground">{rName(d, p.role)} · {cName(d, p.country)}</span></span>
                  </Button></Tip>
                </li>
              ))}
            </ul>
          ) : <p className="text-sm text-muted-foreground">Alle ketenpartners van de leverancier staan in de route.</p>}
          <h3 className="mb-2 mt-4 text-sm font-semibold">Verplichte concessiehouders</h3>
          {used.size ? (
            <ul className="flex flex-col gap-1 text-sm">
              {[...used].map((cid) => { const c = d.concessions.find((x) => x.id === cid)!; const h = d.partners.find((x) => x.id === c.holder); const inr = rt.some((x) => x.partner === c.holder); return (
                <li key={cid} className="flex items-center justify-between gap-2"><span>{h?.name} <span className="text-muted-foreground">· concessie {c.no}</span></span><Pill tone={inr ? "green" : "red"}>{inr ? "In route" : "Ontbreekt"}</Pill></li>
              ); })}
            </ul>
          ) : <p className="text-sm text-muted-foreground">Nog geen bronnen toegewezen.</p>}
        </Card>
        <Card id="h-route" title="Route van deze zending" sub="Alleen de ketenpartners die deze zending daadwerkelijk heeft doorlopen. De volgorde volgt uit voorganger en opvolger in het leveranciersdossier.">
          {rt.length ? (
            <div className="overflow-x-auto">
              <Table>
                <TableCaption className="sr-only">Route van deze zending</TableCaption>
                <TableHeader><TableRow>{["Nr", "Partner", "Rol", "Voorganger", "Opvolger", "Kwalificatie"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}<TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
                <TableBody>
                  {[...rt].sort((a, b) => (d.partners.find((y) => y.id === a.partner)?.no ?? "").localeCompare(d.partners.find((y) => y.id === b.partner)?.no ?? "", "nl", { numeric: true })).map((x) => { const p = d.partners.find((y) => y.id === x.partner); const n = p ? partnerOpen(d, qs, p.id) : 0; const nm = p?.name ?? x.partner; return (
                    <TableRow key={x.id}>
                      <TableCell>{p?.no || "—"}</TableCell>
                      <TableHead scope="row" className="font-medium">{nm}</TableHead>
                      <TableCell>{p ? rName(d, p.role) : ""}</TableCell>
                      <TableCell>{link(p?.prev, "begin")}</TableCell>
                      <TableCell>{link(p?.next, "afnemer")}</TableCell>
                      <TableCell>{n ? <Pill tone="red">{n} open punt(en)</Pill> : <Pill tone="green">Gekwalificeerd</Pill>}</TableCell>
                      <TableCell className="whitespace-nowrap text-right">
                        <Tip why={editWhy}><Button size="icon-sm" variant="ghost" disabled={!canEdit} aria-label={`${nm} uit route verwijderen`} onClick={() => onDel(x.id)}><Trash2 aria-hidden="true" /></Button></Tip>
                      </TableCell>
                    </TableRow>
                  ); })}
                </TableBody>
              </Table>
            </div>
          ) : <p className="py-4 text-center text-sm text-muted-foreground">Nog geen partners in de route.</p>}
        </Card>
      </div>
    </div>
  );
}

/* ---------- tab: controles & vrijgave ---------- */
function TabCtl(p: {
  d: Data; sh: Shipment; r: ShipResult; me: Data["users"][number]; has: (x: Perm) => boolean; locked: boolean; why: (x: Perm, lock?: boolean) => string; onGoto: (t: STab) => void;
  onCtl: (k: string, l: string) => void; onRisk: () => void; onRiskClose: (id: string) => void; onFreeze: () => void; onDds: () => void; onRelease: (prep: string, note: string) => string; onRevoke: () => void;
}) {
  const { d, sh, r, me, has, locked, why } = p;
  const preps = d.users.filter((x) => x.id !== me.id && x.active && ucan(d, x, "ship.edit"));
  const [prep, setPrep] = useState(preps[0]?.id ?? "");
  const [note, setNote] = useState("");
  const [err, setErr] = useState("");
  const mctl = (k: string) => d.controls.find((y) => y.ship === sh.id && y.type === k);
  const okN = CTL.filter(([k, , auto]) => (auto ? r.auto[k] === "OK" : mctl(k)?.result === "OK")).length;
  const rs = d.risks.filter((x) => x.ship === sh.id);
  const hist = d.releases.filter((x) => x.ship === sh.id).slice().reverse();
  const grouped = (Object.keys(TAB_LONG) as STab[]).map((t) => [t, r.I.filter((i) => i.tab === t)] as const).filter(([, it]) => it.length);
  const ddsMsg = ddsGap(sh);
  const prepOk = preps.some((u) => u.id === prep) ? prep : preps[0]?.id ?? "";

  return (
    <div className="grid gap-4 xl:grid-cols-2">
      <div className="flex flex-col gap-4">
        <Card id="h-open" title={<>Open punten <span className="text-sm font-normal text-muted-foreground">· {r.I.length}</span></>}>
          {r.I.length ? (
            <div className="flex flex-col gap-3">
              {grouped.map(([t, it]) => (
                <div key={t}>
                  <h3 className="mb-1 text-xs font-semibold uppercase tracking-wide text-muted-foreground">{TAB_LONG[t]} · {it.length}</h3>
                  <ul className="flex flex-col gap-1.5">
                    {it.map((z, i) => (
                      <li key={i} className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", z.block ? TONE.red : TONE.amber)}>
                        <span className="flex-1"><b>{z.m}</b>{z.sub && <span className="block text-xs">{z.sub}</span>}</span>
                        {t !== "ctl" && <Button size="xs" variant="outline" onClick={() => p.onGoto(t)}>Ga naar<span className="sr-only"> {TAB_LONG[t]}</span><ArrowRight aria-hidden="true" /></Button>}
                      </li>
                    ))}
                  </ul>
                </div>
              ))}
            </div>
          ) : <p className={cn("rounded-md border p-3 text-sm", TONE.green)}><b>Geen open punten.</b> {r.rel ? "De zending is vrijgegeven." : "De zending kan worden vrijgegeven."}</p>}
        </Card>

        <Card id="h-ctl" title="8 EUDR-controles" action={<span className="rounded border px-2 py-0.5 text-xs">{okN} / 8 OK</span>}>
          <div className="overflow-x-auto">
            <Table>
              <TableCaption className="sr-only">EUDR-controles</TableCaption>
              <TableHeader><TableRow>{["Controle", "Soort", "Resultaat", "Onderbouwing"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}<TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
              <TableBody>
                {CTL.map(([k, l, auto]) => {
                  const x = auto ? undefined : mctl(k);
                  const res = auto ? r.auto[k] : x?.result ?? "Open";
                  return (
                    <TableRow key={k}>
                      <TableHead scope="row" className="font-medium">{l}</TableHead>
                      <TableCell><span className="rounded border px-1.5 py-0.5 text-xs">{auto ? "Automatisch" : "Handmatig"}</span></TableCell>
                      <TableCell><Pill tone={res === "OK" ? "green" : res === "Issue" ? "red" : "amber"}>{res}</Pill></TableCell>
                      <TableCell className="max-w-64 text-sm">{auto ? <span className="text-muted-foreground">Automatisch afgeleid uit de open punten</span> : x ? <>{x.note}<span className="block text-xs text-muted-foreground">{x.by} · {fmt(x.on)}</span></> : <span className="text-muted-foreground">Nog niet beoordeeld</span>}</TableCell>
                      <TableCell className="text-right">{!auto && <Tip why={why("ship.control")}><Button size="xs" variant="outline" disabled={locked || !has("ship.control")} onClick={() => p.onCtl(k, l)}>{x ? "Herbeoordelen" : "Beoordelen"}<span className="sr-only"> {l}</span></Button></Tip>}</TableCell>
                    </TableRow>
                  );
                })}
              </TableBody>
            </Table>
          </div>
          {!has("ship.control") && <p className="mt-2 text-xs text-muted-foreground">Je rol heeft niet het recht “EUDR-controles uitvoeren”.</p>}
        </Card>

        <Card id="h-risk" title="Risico-issues" action={<Tip why={why("ship.risk")}><Button size="sm" disabled={locked || !has("ship.risk")} onClick={p.onRisk}><Plus aria-hidden="true" />Risico-issue</Button></Tip>}>
          {rs.length ? (
            <ul className="flex flex-col gap-2">
              {rs.map((x) => (
                <li key={x.id} className="rounded-md border p-3 text-sm">
                  <div className="flex flex-wrap items-start gap-2">
                    <div className="min-w-0 flex-1">
                      <b>{x.title}</b>
                      <span className="block text-xs text-muted-foreground">{x.id}{x.ctl ? ` · ${CTL.find((c) => c[0] === x.ctl)?.[1] ?? ""}` : ""} · {x.by} · {fmt(x.on)}</span>
                      {x.desc && <span className="block text-xs text-muted-foreground">{x.desc}</span>}
                    </div>
                    <Pill tone={x.status === "Open" ? "red" : "green"}>{x.status}</Pill>
                    {x.status === "Open" && <Tip why={why("ship.risk")}><Button size="xs" disabled={locked || !has("ship.risk")} onClick={() => p.onRiskClose(x.id)}>Sluiten<span className="sr-only"> {x.title}</span></Button></Tip>}
                  </div>
                  {x.status !== "Open" && <p className="mt-2 border-t pt-2"><b>Maatregel:</b> {x.measure}<span className="block text-muted-foreground">{x.closeNote}</span><span className="block text-xs text-muted-foreground">{x.closedBy} · {fmt(x.closedOn)}</span></p>}
                </li>
              ))}
            </ul>
          ) : <p className="text-sm text-muted-foreground">Geen risico-issues vastgelegd.</p>}
        </Card>
      </div>

      <div className="flex flex-col gap-4">
        <Card id="h-pack" title={<span className="flex items-center gap-2">Evidence pack {!r.pk ? <Pill tone="amber">Nog niet bevroren</Pill> : r.fresh ? <Pill tone="green">Actueel</Pill> : <Pill tone="red">Verouderd</Pill>}</span>}>
          <p className="text-sm text-muted-foreground">De bronketen bevat nu {r.cd.length} goedgekeurde documenten. Bij bevriezen worden precies deze documenten vastgelegd.</p>
          {r.pk && (
            <>
              <KV items={[["Laatste pack", r.pk.id], ["Bevroren", `${fmt(r.pk.on)} door ${r.pk.by}`]]} />
              <details className="mt-2"><summary className="cursor-pointer text-sm font-medium">Inhoud bekijken ({r.pk.items.length} documenten)</summary><PackTable items={r.pk.items} caption={`Inhoud ${r.pk.id}`} /></details>
            </>
          )}
          <div className="mt-3 flex flex-wrap items-center gap-2">
            <Tip why={why("ship.pack")}><Button disabled={!!r.pre || locked || !has("ship.pack")} onClick={p.onFreeze}><Snowflake aria-hidden="true" />Evidence pack bevriezen</Button></Tip>
            {!!r.pre && !locked && <span className="text-xs text-muted-foreground">Kan pas als alle andere open punten ({r.pre}) zijn opgelost.</span>}
          </div>
        </Card>

        <Card id="h-dds" title={<span className="flex items-center gap-2">DDS (TRACES) {!sh.ddsRef ? <Pill tone="amber">Nog niet vastgelegd</Pill> : ddsMsg ? <Pill tone="red">Niet geldig</Pill> : <Pill tone="green">{sh.ddsSt}</Pill>}</span>}
          action={<Tip why={why("ship.dds")}><Button size="sm" variant={sh.ddsRef ? "outline" : "default"} disabled={locked || !has("ship.dds")} onClick={p.onDds}><FileCheck2 aria-hidden="true" />{sh.ddsRef ? "Wijzigen" : "DDS vastleggen"}</Button></Tip>}>
          <p className="text-sm text-muted-foreground">Leg hier de due diligence statement vast die je terugkrijgt uit TRACES. De zending kan alleen worden vrijgegeven met een geldige DDS (status Ingediend of Beschikbaar).</p>
          {sh.ddsRef || sh.ddsVer ? (
            <>
              <KV items={[["Referentienummer", sh.ddsRef || "—"], ["Verificatienummer", sh.ddsVer || "—"], ["Ingediend op", sh.ddsOn ? fmt(sh.ddsOn) : "—"], ["Status in TRACES", sh.ddsSt || "—"], ["Vastgelegd", sh.ddsBy ? `${fmt(sh.ddsAt ?? "")} door ${sh.ddsBy}` : "—"], ...(sh.ddsNote ? [["Opmerking", sh.ddsNote] as [string, string]] : [])]} />
              {ddsMsg && <p role="status" className={cn("mt-2 rounded-md border p-2 text-sm", TONE.red)}>{ddsMsg}.</p>}
            </>
          ) : <p className={cn("mt-2 rounded-md border p-2 text-sm", TONE.amber)}>Nog geen DDS-gegevens vastgelegd. Dien de DDS in via TRACES en neem het referentie- en verificatienummer hier over.</p>}
          {!has("ship.dds") && <p className="mt-2 text-xs text-muted-foreground">Je rol heeft niet het recht “DDS-gegevens uit TRACES vastleggen”.</p>}
        </Card>

        <Card id="h-rel" title={<span className="flex items-center gap-2">Vrijgave (vier-ogen) <Pill tone={SST[r.st][1]}>{SST[r.st][0]}</Pill></span>}>
          {r.rel ? (
            <>
              <p className={cn("rounded-md border p-3 text-sm", TONE.green)}><b>Vrijgegeven op {fmt(r.rel.on)}</b><span className="block">Voorbereid door {r.rel.prep} · vrijgegeven door {r.rel.appr} · pack {r.rel.pack}{sh.ddsRef ? ` · DDS ${sh.ddsRef}` : ""}</span></p>
              <Tip why={why("ship.release", false)}><Button className="mt-3" variant="destructive" disabled={!has("ship.release")} onClick={p.onRevoke}><Undo2 aria-hidden="true" />Vrijgave intrekken</Button></Tip>
            </>
          ) : (
            <form className="grid gap-3 sm:grid-cols-2" onSubmit={(e) => { e.preventDefault(); if (!has("ship.release")) return; const m = p.onRelease(prepOk, note.trim()); setErr(m); if (!m) setNote(""); }}>
              {!has("ship.release") && <div className="sm:col-span-2"><Warn>Je rol heeft niet het recht “Zending vrijgeven”.</Warn></div>}
              <div className="grid gap-1.5">
                <Label htmlFor="rl-prep">Voorbereid door *</Label>
                <NativeSelect id="rl-prep" className="w-full" value={prepOk} onChange={(e) => setPrep(e.target.value)}>
                  {preps.length ? preps.map((u) => <NativeSelectOption key={u.id} value={u.id}>{u.name} ({d.uroles.find((x) => x.id === u.role)?.name})</NativeSelectOption>) : <NativeSelectOption value="">— geen andere gebruiker met recht Zending wijzigen —</NativeSelectOption>}
                </NativeSelect>
              </div>
              <div className="grid gap-1.5"><Label htmlFor="rl-by">Vrijgegeven door</Label><Input id="rl-by" readOnly value={me.name} /></div>
              <div className="grid gap-1.5 sm:col-span-2"><Label htmlFor="rl-note">Opmerking</Label><Input id="rl-note" maxLength={200} value={note} onChange={(e) => setNote(e.target.value)} /></div>
              {err && <p role="alert" className={cn("rounded-md border p-2 text-sm sm:col-span-2", TONE.red)}>{err}</p>}
              <div className="flex flex-wrap items-center gap-2 sm:col-span-2">
                <Tip why={why("ship.release", false)}><Button type="submit" disabled={r.I.length > 0 || !has("ship.release")}><Check aria-hidden="true" />Zending vrijgeven</Button></Tip>
                <span id="rl-help" className="text-xs text-muted-foreground">{ddsMsg && !r.I.some((i) => !i.dds) ? "Leg eerst een geldige DDS uit TRACES vast." : r.I.length ? `Los eerst alle ${r.I.length} open punten op.` : "Vier-ogenprincipe: voorbereider ≠ vrijgever."}</span>
              </div>
            </form>
          )}
        </Card>

        <Card id="h-hist" title="Historie vrijgaven">
          {hist.length ? (
            <div className="overflow-x-auto">
              <Table>
                <TableCaption className="sr-only">Historie vrijgaven</TableCaption>
                <TableHeader><TableRow>{["ID", "Datum", "Door", "Pack", "Status"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}</TableRow></TableHeader>
                <TableBody>{hist.map((x) => (
                  <TableRow key={x.id}>
                    <TableHead scope="row" className="font-medium">{x.id}</TableHead><TableCell>{fmt(x.on)}</TableCell>
                    <TableCell>{x.appr}<span className="block text-xs text-muted-foreground">voorb. {x.prep}</span></TableCell><TableCell>{x.pack}</TableCell>
                    <TableCell><Pill tone={x.current ? "green" : "gray"}>{x.current ? "Actueel" : "Ingetrokken"}</Pill></TableCell>
                  </TableRow>
                ))}</TableBody>
              </Table>
            </div>
          ) : <p className="text-sm text-muted-foreground">Nog niet vrijgegeven.</p>}
        </Card>
      </div>
    </div>
  );
}
