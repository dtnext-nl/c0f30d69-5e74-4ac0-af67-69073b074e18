import { useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { Link, useParams } from "react-router-dom";
import { ArrowLeft, ArrowRight, Check, Pencil, Plus, RotateCcw, ShieldCheck, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Table, TableBody, TableCaption, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { LiveStatus } from "@/components/live-status";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useMe } from "@/components/user-switcher";
import { useConfirm } from "@/hooks/use-confirm";
import { useRecords, type SaveState } from "@/data/sharepoint";
import { cn } from "@/lib/utils";
import { toast } from "sonner";
import { ChainFlow } from "@/components/chain-flow";
import {
  TODAY, addMonths, areasOf, cName, chainEdges, companyName, nextPartnerNo, pLabel, consOf, fmt, isHolder, nid, opsOf, partnersOf, qualify, rName, reqsFor, spOf, ucan, valArea, valCon, valOp, valPartner, valSup,
  type Data, type Issue, type Perm, type Supplier, type Tab,
} from "@/data/eudr";
import {
  ApproveForm, Avatar, DocsBlock, FormDialog, KV, Pill, QS, RejectDialog, TONE, UploadDialog, activeOf, countryOpts, n2s, s2n, supFields, supFromV,
  type Field, type FormSpec,
} from "@/pages/home";

type DTab = Tab | "kw";
type Upd = (fn: (x: Data) => Data, action?: string) => Promise<boolean>;
const TABNAME: Record<Tab, string> = { alg: "Algemeen", sc: "Supply chain", src: "Bronnen" };

export function LeverancierPage() {
  const { id = "" } = useParams();
  const { query, data, state, update } = useRecords();
  if (query.isPending) return <div id="werkgebied" tabIndex={-1} className="p-6"><LoadingState /></div>;
  if (query.isError || !data) {
    return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <ConnectorErrorState error={query.error} connector="SharePoint" action={<Button variant="outline" onClick={() => void query.refetch()}>Opnieuw proberen</Button>} />
      </div>
    );
  }
  const s = data.suppliers.find((x) => x.id === id);
  if (!s) return (
    <div id="werkgebied" tabIndex={-1} className="p-6">
      <p className="mb-3">Leverancier {id} bestaat niet (meer).</p>
      <Button asChild variant="outline"><Link to="/"><ArrowLeft aria-hidden="true" />Naar leveranciers</Link></Button>
    </div>
  );
  return <Dossier key={s.id} d={data} s={s} state={state} update={update} />;
}

function Card({ title, id, action, sub, children, className, head }: { title: ReactNode; id: string; action?: ReactNode; sub?: ReactNode; children: ReactNode; className?: string; head?: ReactNode }) {
  return (
    <section aria-labelledby={id} className={cn("rounded-lg border bg-card p-4", className)}>
      <div className="mb-3 flex flex-wrap items-start gap-3">
        {head}
        <div className="min-w-0 flex-1"><h2 id={id} className="font-semibold">{title}</h2>{sub && <p className="text-sm text-muted-foreground">{sub}</p>}</div>
        {action && <div className="flex flex-wrap gap-1.5">{action}</div>}
      </div>
      {children}
    </section>
  );
}
const NI = <span className="italic text-muted-foreground">niet ingevuld</span>;
const kv = (items: [string, string | null | undefined][]): [string, ReactNode][] => items.map(([k, v]) => [k, v ? v : NI]);
const Empty = ({ children }: { children: ReactNode }) => <div className="flex flex-col items-center gap-2 rounded-md border border-dashed p-6 text-center text-sm text-muted-foreground">{children}</div>;
const Badge = ({ n }: { n: number }) => n ? <span className="ml-auto grid min-w-6 place-items-center rounded-full bg-red-600 px-1.5 text-xs font-semibold text-white">{n}<span className="sr-only"> open {n === 1 ? "punt" : "punten"}</span></span> : null;
const NODE_STYLE: Record<string, [string, string]> = { p: ["H", "bg-emerald-700"], c: ["C", "bg-sky-700"], o: ["J", "bg-amber-600"], a: ["K", "bg-violet-700"] };
const NodeIcon = ({ t, big }: { t: string; big?: boolean }) => <span aria-hidden="true" className={cn("grid shrink-0 place-items-center rounded-lg font-bold text-white", NODE_STYLE[t][1], big ? "size-9" : "size-7 text-xs")}>{NODE_STYLE[t][0]}</span>;

function Dossier({ d, s, state, update }: { d: Data; s: Supplier; state: SaveState; update: Upd }) {
  const confirm = useConfirm();
  const me = useMe(d);
  const myRole = d.uroles.find((x) => x.id === me.role);
  const can = (p: Perm) => ucan(d, me, p);
  const initTab = new URLSearchParams(window.location.search).get("tab") as DTab;
  const [tab, setTab] = useState<DTab>(["alg", "sc", "src", "kw"].includes(initTab) ? initTab : "alg");
  const [partnerSel, setPartner] = useState<string | null>(null);
  const [nodeSel, setNode] = useState<string | null>(null);
  const [form, setForm] = useState<FormSpec | null>(null);
  const [upload, setUpload] = useState<{ req: string; ent: string } | null>(null);
  const [reject, setReject] = useState<string | null>(null);
  const [live, setLive] = useState({ n: 0, m: "" });
  const tabRef = useRef<HTMLDivElement>(null);
  const detailRef = useRef<HTMLDivElement>(null);

  const r = useMemo(() => qualify(d, s.id), [d, s.id]);
  const commit = (m: string, fn: (x: Data) => Data) => { void update(fn, m).then((ok) => { if (ok) setLive((o) => ({ n: o.n + 1, m })); }); };
  const by = (t: Tab) => r.issues.filter((i) => i.tab === t).length;
  const go = (t: DTab) => { setTab(t); requestAnimationFrame(() => tabRef.current?.focus()); };
  const gotoIssue = (i: Issue) => {
    if (i.tab === "sc" && i.node.startsWith("p:")) setPartner(i.node.slice(2));
    if (i.tab === "src") setNode(i.node);
    go(i.tab);
  };

  const ps = partnersOf(d, s.id);
  const partner = ps.find((p) => p.id === partnerSel) ?? ps[0];
  const holders = ps.filter((p) => isHolder(d, p));
  const nodes: string[] = [];
  holders.forEach((p) => { nodes.push("p:" + p.id); consOf(d, p.id).forEach((c) => { nodes.push("c:" + c.id); opsOf(d, c.id).forEach((o) => { nodes.push("o:" + o.id); areasOf(d, o.id).forEach((a) => nodes.push("a:" + a.id)); }); }); });
  const node = nodeSel && nodes.includes(nodeSel) ? nodeSel : nodes[0];
  const pickNode = (k: string) => setNode(k);

  /* ----- forms ----- */
  const editSupplier = () => setForm({
    title: "Leverancier wijzigen", fields: supFields(d, s), init: { ...s, prod: s.prod.join(",") } as unknown as Record<string, string>, validate: (v) => valSup(d, v, s.id),
    save: (v) => commit("Leverancier opgeslagen.", (x) => ({ ...x, suppliers: x.suppliers.map((y) => (y.id === s.id ? supFromV(v, s.id) : y)) })),
  });
  const partnerFields = (cur?: { role: string; country: string }, selfId?: string): Field[] => [
    { k: "name", l: "Naam", req: true, full: true }, { k: "role", l: "Rol", type: "select", req: true, opts: [["", "— kies rol —"], ...activeOf(d.roles, cur ? [cur.role] : []).map((x) => [x.id, x.name + (x.holder ? " (concessiehouder)" : "") + (x.active ? "" : " (inactief)")] as [string, string])] },
    { k: "country", l: "Land", type: "select", req: true, opts: countryOpts(d, "— kies land —", cur ? [cur.country] : []) }, { k: "reg", l: "Registratienummer", req: true },
    { k: "no", l: "Ketenpartnernummer", req: true, hint: "Uniek binnen deze leverancier." },
    { k: "prev", l: "Voorgaande ketenpartner", type: "select", opts: [["", "— geen (begin van de keten) —"], ...ps.filter((x) => x.id !== selfId).map((x) => [x.id, `${pLabel(x)} (${rName(d, x.role)})`] as [string, string])],
      hint: "Mag alleen leeg zijn bij een rol waarvoor dat in Stamdata › Ketenpartnerrollen is toegestaan." },
    { k: "next", l: "Opvolgende ketenpartner", type: "select", opts: [["", `— geen (levert aan ${companyName(d)}) —`], ...ps.filter((x) => x.id !== selfId).map((x) => [x.id, `${pLabel(x)} (${rName(d, x.role)})`] as [string, string])],
      hint: "Mag alleen leeg zijn bij een rol waarvoor dat in Stamdata › Ketenpartnerrollen is toegestaan." },
  ];
  const partnerForm = (id: string | null) => {
    const p = id ? d.partners.find((x) => x.id === id) : undefined;
    setForm({
      title: p ? "Ketenpartner wijzigen" : "Ketenpartner toevoegen", fields: partnerFields(p, id ?? undefined),
      init: p ? { name: p.name, role: p.role, country: p.country, reg: p.reg, no: p.no, prev: p.prev, next: p.next } : { role: "", country: s.country, no: nextPartnerNo(d, s.id), prev: "", next: "" },
      validate: (v) => valPartner(d, v, s.id, id),
      save: (v) => {
        const pid = id ?? nid("PRT-", d.partners);
        const rec = { id: pid, sup: s.id, name: v.name, role: v.role, country: v.country, reg: v.reg ?? "", no: (v.no ?? "").trim(), prev: v.prev ?? "", next: v.next ?? "" };
        commit(p ? "Ketenpartner opgeslagen." : `Ketenpartner ${v.name} toegevoegd.`, (x) => {
          const list = p ? x.partners.map((y) => (y.id === id ? rec : y)) : [...x.partners, rec];
          /* tegenkant automatisch invullen als die nog leeg is */
          return { ...x, partners: list.map((y) => {
            if (y.id === rec.prev && !y.next) return { ...y, next: pid };
            if (y.id === rec.next && !y.prev) return { ...y, prev: pid };
            return y;
          }) };
        });
        setPartner(pid);
      },
    });
  };
  const conForm = (holder: string, id: string | null) => {
    const c = id ? d.concessions.find((x) => x.id === id) : undefined;
    const hp = d.partners.find((x) => x.id === holder);
    setForm({
      title: c ? "Concessie wijzigen" : "Concessie toevoegen",
      fields: [{ k: "no", l: "Concessienummer", req: true }, { k: "country", l: "Land", type: "select", req: true, opts: countryOpts(d, "— kies land —", c ? [c.country] : []).slice(1) }, { k: "region", l: "Regio" }, { k: "ha", l: "Oppervlakte (ha)", type: "number" }, { k: "from", l: "Geldig van", type: "date" }, { k: "to", l: "Geldig tot", type: "date", req: true }],
      init: c ? { no: c.no, country: c.country, region: c.region, ha: n2s(c.ha), from: c.from, to: c.to } : { country: hp?.country ?? "" },
      validate: (v) => valCon(d, v, id),
      save: (v) => {
        const cid = id ?? nid("CON-", d.concessions);
        const rec = { id: cid, holder, no: v.no, country: v.country, region: v.region, ha: s2n(v.ha), from: v.from, to: v.to };
        commit(c ? "Concessie opgeslagen." : `Concessie ${v.no} toegevoegd.`, (x) => ({ ...x, concessions: c ? x.concessions.map((y) => (y.id === id ? rec : y)) : [...x.concessions, rec] }));
        setNode("c:" + cid);
      },
    });
  };
  const opForm = (cid: string, id: string | null) => {
    const o = id ? d.ops.find((x) => x.id === id) : undefined;
    setForm({
      title: o ? "Operationeel jaar wijzigen" : "Operationeel jaar toevoegen",
      fields: [{ k: "year", l: "Jaar", type: "number", req: true }, { k: "pao", l: "PAO-nummer", req: true }, { k: "from", l: "Geldig van", type: "date", req: true }, { k: "to", l: "Geldig tot", type: "date", req: true }],
      init: o ? { year: String(o.year), pao: o.pao, from: o.from, to: o.to } : {},
      validate: (v) => valOp(d, v, cid, id),
      save: (v) => {
        const oid = id ?? nid("OPS-", d.ops);
        const rec = { id: oid, con: cid, year: +v.year, pao: v.pao, from: v.from, to: v.to };
        commit(o ? "Operationeel jaar opgeslagen." : `Operationeel jaar ${v.year} toegevoegd.`, (x) => ({ ...x, ops: o ? x.ops.map((y) => (y.id === id ? rec : y)) : [...x.ops, rec] }));
        setNode("o:" + oid);
      },
    });
  };
  const areaForm = (oid: string, id: string | null) => {
    const a = id ? d.areas.find((x) => x.id === id) : undefined;
    setForm({
      title: a ? "Kapvak wijzigen" : "Kapvak toevoegen",
      fields: [{ k: "code", l: "Kapvakcode", req: true }, { k: "aac", l: "AAC-nummer", req: true }, { k: "ha", l: "Oppervlakte (ha)", type: "number" }],
      init: a ? { code: a.code, aac: a.aac, ha: n2s(a.ha) } : {},
      validate: (v) => valArea(d, v, oid, id),
      save: (v) => {
        const aid = id ?? nid("KAP-", d.areas);
        const rec = { id: aid, op: oid, code: v.code, aac: v.aac, ha: s2n(v.ha) };
        commit(a ? "Kapvak opgeslagen." : `Kapvak ${v.code} toegevoegd.`, (x) => ({ ...x, areas: a ? x.areas.map((y) => (y.id === id ? rec : y)) : [...x.areas, rec] }));
        setNode("a:" + aid);
      },
    });
  };
  const speciesForm = (aid: string) => {
    if (!activeOf(d.species).some((x) => !spOf(d, aid).some((y) => y.sp === x.id))) { toast.warning("Alle actieve houtsoorten zijn al gekoppeld."); return; }
    speciesFormOpen(aid);
  };
  const speciesFormOpen = (aid: string) => setForm({
    title: "Houtsoort toevoegen",
    fields: [{ k: "sp", l: "Houtsoort", type: "select", req: true, full: true, opts: [["", "— kies houtsoort —"], ...activeOf(d.species).map((x) => [x.id, `${x.trade} — ${x.sci} (CN ${x.cn || "—"})`] as [string, string])] }, { k: "vol", l: "Geschat volume (m³)", type: "number", req: true }],
    init: { sp: "" },
    validate: (v) => {
      if (!v.sp) return "Kies een houtsoort.";
      if (spOf(d, aid).some((x) => x.sp === v.sp)) return "Deze houtsoort is al vastgelegd voor dit kapvak.";
      if (!(Number(v.vol.replace(",", ".")) > 0)) return "Volume moet groter zijn dan 0.";
    },
    save: (v) => commit("Houtsoort toegevoegd.", (x) => ({ ...x, areaSpecies: [...x.areaSpecies, { id: nid("LAS-", x.areaSpecies), area: aid, sp: v.sp, vol: Number(v.vol.replace(",", ".")) }] })),
  });
  const remove = async (kind: "p" | "c" | "o" | "a", id: string, label: string) => {
    const blocked =
      (kind === "p" && consOf(d, id).length) ? "Verwijder eerst de concessies van deze partner." :
      (kind === "p" && d.routes.some((x) => x.partner === id)) ? "Deze partner komt voor in de route van een zending." :
      (kind === "p" && d.partners.some((x) => x.prev === id || x.next === id)) ? `Deze partner is voorganger of opvolger van ${d.partners.filter((x) => x.prev === id || x.next === id).map((x) => x.name).join(", ")}. Pas eerst die ketenpartner(s) aan.` :
      (kind === "c" && opsOf(d, id).length) ? "Verwijder eerst de operationele jaren van deze concessie." :
      (kind === "o" && areasOf(d, id).length) ? "Verwijder eerst de kapvakken van dit jaar." :
      (kind === "a" && d.allocs.some((x) => x.area === id)) ? "Dit kapvak is gebruikt in een zending." : "";
    if (blocked) { await confirm({ title: `${label} kan niet worden verwijderd`, description: blocked, confirmLabel: "Begrepen", cancelLabel: "Sluiten" }); return; }
    if (!(await confirm({ title: `${label} verwijderen?`, description: kind === "a" ? "De gekoppelde houtsoorten en documenten van dit kapvak worden ook verwijderd." : "Gekoppelde documenten worden ook verwijderd.", confirmLabel: "Verwijderen", destructive: true }))) return;
    const coll = { p: "partners", c: "concessions", o: "ops", a: "areas" }[kind] as "partners" | "concessions" | "ops" | "areas";
    commit(`${label} verwijderd.`, (x) => ({
      ...x, [coll]: (x[coll] as { id: string }[]).filter((y) => y.id !== id), docs: x.docs.filter((y) => y.ent !== id),
      areaSpecies: kind === "a" ? x.areaSpecies.filter((y) => y.area !== id) : x.areaSpecies,
    }));
    if (kind === "p") setPartner(null); else setNode(null);
    requestAnimationFrame(() => tabRef.current?.focus());
  };
  const unlinkSpecies = async (lid: string, name: string) => {
    const ls = d.areaSpecies.find((y) => y.id === lid);
    if (!ls) return;
    const used = d.allocs.some((a) => a.area === ls.area && d.shipLines.find((l) => l.id === a.line)?.sp === ls.sp);
    if (used) { await confirm({ title: `${name} kan niet worden ontkoppeld`, description: "Ontkoppelen niet mogelijk: deze houtsoort uit dit kapvak is gebruikt in een zending.", confirmLabel: "Begrepen", cancelLabel: "Sluiten" }); return; }
    if (!(await confirm({ title: `${name} ontkoppelen?`, description: "De houtsoort wordt van dit kapvak verwijderd.", confirmLabel: "Ontkoppelen", destructive: true }))) return;
    detailRef.current?.focus();
    commit("Houtsoort verwijderd.", (z) => ({ ...z, areaSpecies: z.areaSpecies.filter((y) => y.id !== lid) }));
  };
  const reviewOk = (id: string) => commit("Document goedgekeurd.", (x) => ({ ...x, docs: x.docs.map((y) => (y.id === id ? { ...y, status: "Goedgekeurd", by: me.name, reason: "" } : y)) }));
  const docs = (scope: "Leverancier" | "Ketenpartner" | "Concessie" | "Kapvak", ent: string, country: string, role = "") =>
    <DocsBlock d={d} can={can} onUpload={(req, e) => setUpload({ req, ent: e })} onOk={reviewOk} onReject={setReject} scope={scope} ent={ent} country={country} role={role} />;
  /* follow-up step chosen in the new-supplier wizard */
  const actDone = useRef(false);
  useEffect(() => {
    if (actDone.current) return;
    actDone.current = true;
    const sp = new URLSearchParams(window.location.search);
    const act = sp.get("act");
    if (!act) return;
    window.history.replaceState(null, "", window.location.pathname + (tab !== "alg" ? `?tab=${tab}` : ""));
    if (act === "partner" && can("chain.manage")) partnerForm(null);
    if (act === "doc" && can("doc.upload")) {
      const rq = reqsFor(d, "Leverancier", s.country, "").find((x) => x.mand);
      if (rq) setUpload({ req: rq.id, ent: s.id });
      else setLive((o) => ({ n: o.n + 1, m: "Er zijn geen verplichte leveranciersdocumenten ingesteld." }));
    }
  });
  const editBtn = <Button size="sm" variant="outline" disabled={!can("sup.edit")} onClick={editSupplier}><Pencil aria-hidden="true" />Wijzigen</Button>;

  /* ----- tab: algemeen ----- */
  const Q: [keyof Supplier, string, boolean][] = [["isProducer", "Rechtstreekse producent", false], ["ownsConc", "Eigen concessies", false], ["processes", "Verwerkt hout", false], ["chainKnown", "Supply chain bekend", true], ["geo", "Geolocatie beschikbaar", true]];
  const tabAlg = (
    <>
      <div className="grid gap-4 lg:grid-cols-2">
        <Card id="h-bg" title="Bedrijfsgegevens & contact" action={editBtn}>
          <KV items={kv([["Bedrijfsnaam", s.name], ["Land", cName(d, s.country)], ["Registratienummer", s.reg], ["Fiscaal nummer", s.tax], ["Adres", s.address], ["Plaats", s.city],
            ["Primaire contactpersoon", s.contact], ["E-mail", s.email], ["Telefoon", s.phone], ["Compliance e-mail", s.comp]])} />
        </Card>
        <Card id="h-prof" title="EUDR-profiel" action={editBtn}>
          <dl className="divide-y text-sm">
            {Q.map(([k, l, crit]) => {
              const v = s[k] as string;
              return (
                <div key={k} className="flex items-center justify-between gap-3 py-2"><dt>{l}</dt>
                  <dd>{!v ? <Pill tone="amber">Open</Pill> : v === "Ja" ? <Pill tone="green">Ja</Pill> : <Pill tone={crit ? "red" : "gray"}>Nee</Pill>}</dd></div>
              );
            })}
            <div className="flex items-start justify-between gap-3 py-2"><dt>Productielanden</dt>
              <dd className="flex flex-wrap justify-end gap-1">{s.prod.length ? s.prod.map((c) => <span key={c} className="rounded border px-1.5 py-0.5 text-xs">{cName(d, c)}</span>) : <Pill tone="amber">Open</Pill>}</dd></div>
          </dl>
        </Card>
      </div>
      <Card id="h-ldoc" title="Leveranciersdocumenten" sub="Afgeleid uit Stamdata › Documentvereisten (scope Leverancier)">{docs("Leverancier", s.id, s.country)}</Card>
    </>
  );

  /* ----- tab: supply chain ----- */
  const tabSc = (
    <>
      <ChainFlow ariaLabel={`Handelsketen naar ${companyName(d)}`} buyer={companyName(d)} supplier={s.name} nodes={ps.map((p) => ({ id: p.id, no: p.no, label: rName(d, p.role), name: p.name }))} edges={chainEdges(ps)} />
      <div className="grid gap-4 lg:grid-cols-[340px_minmax(0,1fr)]">
        <Card id="h-kp" title="Ketenpartners" action={<Button size="sm" disabled={!can("chain.manage")} onClick={() => partnerForm(null)}><Plus aria-hidden="true" />Partner</Button>}>
          {ps.length ? (
            <ul className="flex flex-col gap-1.5">
              {ps.map((p) => {
                const n = r.issues.filter((i) => i.tab === "sc" && i.node === "p:" + p.id).length;
                return (
                  <li key={p.id}>
                    <button type="button" aria-pressed={p.id === partner?.id} onClick={() => { setPartner(p.id); requestAnimationFrame(() => detailRef.current?.focus()); }}
                      className={cn("flex w-full items-center gap-2.5 rounded-md border px-2.5 py-2 text-left hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", p.id === partner?.id ? "border-primary ring-1 ring-primary" : "border-border")}>
                      <span className="grid size-6 shrink-0 place-items-center rounded-full bg-muted text-xs font-semibold" aria-hidden="true">{p.no || "·"}</span>
                      <span className="min-w-0"><span className="block font-medium leading-tight">{p.name}</span><span className="block text-xs text-muted-foreground">{rName(d, p.role)} · {cName(d, p.country)}</span></span>
                      {n ? <Badge n={n} /> : <span className="ml-auto"><Pill tone="green">OK</Pill></span>}
                    </button>
                  </li>
                );
              })}
            </ul>
          ) : <Empty>Nog geen ketenpartners. Voeg minimaal één concessiehouder toe.</Empty>}
        </Card>
        <div ref={detailRef} tabIndex={-1} className="outline-none">
          {partner ? (
            <Card id="h-pd" title={partner.name} head={<Avatar name={partner.name} />} sub={`${partner.id}${isHolder(d, partner) ? " · concessiehouder → zie Bronnen" : ""}`}
              action={<><Button size="sm" variant="outline" disabled={!can("chain.manage")} onClick={() => partnerForm(partner.id)}><Pencil aria-hidden="true" />Wijzigen</Button>
                <Button size="sm" variant="outline" disabled={!can("chain.manage")} onClick={() => void remove("p", partner.id, partner.name)}><Trash2 aria-hidden="true" />Verwijderen</Button></>}>
              <KV items={kv([["Rol", rName(d, partner.role)], ["Land", cName(d, partner.country)], ["Registratienummer", partner.reg], ["Ketenpartnernummer", partner.no], ["Voorgaande ketenpartner", pLabel(d.partners.find((x) => x.id === partner.prev)) || (partner.prev ? partner.prev : "— (begin van de keten)")], ["Opvolgende ketenpartner", pLabel(d.partners.find((x) => x.id === partner.next)) || (partner.next ? partner.next : `— (levert aan ${companyName(d)})`)]])} />
              <h3 className="mb-2 mt-4 text-sm font-semibold">Documenten</h3>
              {docs("Ketenpartner", partner.id, partner.country, partner.role)}
            </Card>
          ) : <div className="rounded-lg border bg-card p-4"><Empty>Selecteer of voeg een ketenpartner toe.</Empty></div>}
        </div>
      </div>
    </>
  );

  /* ----- tab: bronnen ----- */
  const nodeCount = (k: string) => r.issues.filter((i) => i.tab === "src" && i.node === k).length;
  const treeBtn = (k: string, lv: number, title: string, sub: string) => (
    <li key={k} style={{ paddingLeft: lv * 18 }}>
      <button type="button" aria-pressed={node === k} onClick={() => { pickNode(k); requestAnimationFrame(() => detailRef.current?.focus()); }}
        className={cn("flex w-full items-center gap-2 rounded-md border px-2 py-1.5 text-left hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", node === k ? "border-primary ring-1 ring-primary" : "border-transparent")}>
        <NodeIcon t={k[0]} />
        <span className="min-w-0"><span className="block truncate text-sm font-medium">{title}</span><span className="block truncate text-xs text-muted-foreground">{sub}</span></span>
        <Badge n={nodeCount(k)} />
      </button>
    </li>
  );
  const tree: ReactNode[] = [];
  holders.forEach((p) => {
    tree.push(treeBtn("p:" + p.id, 0, p.name, `Concessiehouder · ${cName(d, p.country)}`));
    consOf(d, p.id).forEach((c) => {
      tree.push(treeBtn("c:" + c.id, 1, c.no, `Concessie · ${c.region || cName(d, c.country)}`));
      opsOf(d, c.id).forEach((o) => {
        tree.push(treeBtn("o:" + o.id, 2, `${o.year}${o.pao ? " · " + o.pao : ""}`, "Operationeel jaar"));
        areasOf(d, o.id).forEach((a) => tree.push(treeBtn("a:" + a.id, 3, `${a.code}${a.aac ? " · " + a.aac : ""}`, spOf(d, a.id).map((x) => d.species.find((y) => y.id === x.sp)?.trade).join(", ") || "geen houtsoort")));
      });
    });
  });
  const nodeDetail = (() => {
    if (!node) return null;
    const [t, id] = node.split(":");
    const sm = !can("src.manage");
    if (t === "p") {
      const p = d.partners.find((x) => x.id === id)!;
      return (
        <Card id="h-nd" head={<NodeIcon t="p" big />} title={p.name} sub={`Concessiehouder · ${cName(d, p.country)}`}
          action={<Button size="sm" disabled={sm} onClick={() => conForm(p.id, null)}><Plus aria-hidden="true" />Concessie</Button>}>
          <KV items={kv([["Registratienummer", p.reg], ["Aantal concessies", String(consOf(d, p.id).length)]])} />
          <p className="mt-3 text-sm text-muted-foreground">Partnergegevens en -documenten beheer je in het tabblad Supply chain.</p>
        </Card>
      );
    }
    if (t === "c") {
      const c = d.concessions.find((x) => x.id === id)!;
      return (
        <Card id="h-nd" head={<NodeIcon t="c" big />} title={c.no} sub={`Concessie · ${cName(d, c.country)}`}
          action={<><Button size="sm" variant="outline" disabled={sm} onClick={() => conForm(c.holder, c.id)}><Pencil aria-hidden="true" />Wijzigen</Button>
            <Button size="sm" variant="outline" disabled={sm} onClick={() => void remove("c", c.id, "Concessie " + c.no)}><Trash2 aria-hidden="true" />Verwijderen</Button>
            <Button size="sm" disabled={sm} onClick={() => opForm(c.id, null)}><Plus aria-hidden="true" />Operationeel jaar</Button></>}>
          <KV items={kv([["Land", cName(d, c.country)], ["Regio", c.region], ["Oppervlakte (ha)", c.ha != null ? c.ha.toLocaleString("nl-NL") : ""], ["Geldigheid", c.from || c.to ? `${fmt(c.from)} t/m ${fmt(c.to)}` : ""]])} />
          <h3 className="mb-2 mt-4 text-sm font-semibold">Documenten concessie</h3>
          {docs("Concessie", c.id, c.country)}
        </Card>
      );
    }
    if (t === "o") {
      const o = d.ops.find((x) => x.id === id)!;
      const c = d.concessions.find((x) => x.id === o.con);
      return (
        <Card id="h-nd" head={<NodeIcon t="o" big />} title={`Operationeel jaar ${o.year}`} sub={c?.no}
          action={<><Button size="sm" variant="outline" disabled={sm} onClick={() => opForm(o.con, o.id)}><Pencil aria-hidden="true" />Wijzigen</Button>
            <Button size="sm" variant="outline" disabled={sm} onClick={() => void remove("o", o.id, "Operationeel jaar " + o.year)}><Trash2 aria-hidden="true" />Verwijderen</Button>
            <Button size="sm" disabled={sm} onClick={() => areaForm(o.id, null)}><Plus aria-hidden="true" />Kapvak</Button></>}>
          <KV items={kv([["Jaar", String(o.year)], ["PAO-nummer", o.pao], ["Geldig van", o.from ? fmt(o.from) : ""], ["Geldig tot", o.to ? fmt(o.to) : ""], ["Aantal kapvakken", String(areasOf(d, o.id).length)]])} />
        </Card>
      );
    }
    const a = d.areas.find((x) => x.id === id)!;
    const o = d.ops.find((x) => x.id === a.op);
    const c = d.concessions.find((x) => x.id === o?.con);
    const sp = spOf(d, a.id);
    return (
      <Card id="h-nd" head={<NodeIcon t="a" big />} title={`Kapvak ${a.code}`} sub={`${c?.no ?? ""} · ${o?.year ?? ""}`}
        action={<><Button size="sm" variant="outline" disabled={sm} onClick={() => areaForm(a.op, a.id)}><Pencil aria-hidden="true" />Wijzigen</Button>
          <Button size="sm" variant="outline" disabled={sm} onClick={() => void remove("a", a.id, "Kapvak " + a.code)}><Trash2 aria-hidden="true" />Verwijderen</Button></>}>
        <KV items={kv([["Kapvakcode", a.code], ["AAC-nummer", a.aac], ["Oppervlakte (ha)", a.ha != null ? a.ha.toLocaleString("nl-NL") : ""]])} />
        <div className="mb-2 mt-4 flex items-center justify-between gap-2"><h3 className="text-sm font-semibold">Houtsoorten</h3><Button size="sm" disabled={sm} onClick={() => speciesForm(a.id)}><Plus aria-hidden="true" />Houtsoort</Button></div>
        {sp.length ? (
          <div className="overflow-x-auto"><Table>
            <TableCaption className="sr-only">Houtsoorten in kapvak {a.code}</TableCaption>
            <TableHeader><TableRow><TableHead scope="col">Handelsnaam</TableHead><TableHead scope="col">Wetenschappelijke naam</TableHead><TableHead scope="col">CN-code</TableHead><TableHead scope="col">Geschat volume</TableHead><TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
            <TableBody>{sp.map((x) => {
              const w = d.species.find((y) => y.id === x.sp);
              return (
                <TableRow key={x.id}>
                  <TableHead scope="row" className="font-semibold">{w?.trade ?? x.sp}</TableHead><TableCell><i>{w?.sci}</i></TableCell><TableCell>{w?.cn || "—"}</TableCell>
                  <TableCell className="tabular-nums">{`${x.vol.toLocaleString("nl-NL")} m³`}</TableCell>
                  <TableCell className="text-right"><Button size="icon" variant="ghost" className="size-7" aria-label={`${w?.trade ?? x.sp} verwijderen`} disabled={sm}
                    onClick={() => void unlinkSpecies(x.id, w?.trade ?? x.sp)}><Trash2 aria-hidden="true" /></Button></TableCell>
                </TableRow>
              );
            })}</TableBody>
          </Table></div>
        ) : <p className="text-sm text-muted-foreground">Nog geen houtsoort gekoppeld.</p>}
        <h3 className="mb-2 mt-4 text-sm font-semibold">Documenten kapvak</h3>
        {docs("Kapvak", a.id, c?.country ?? "")}
      </Card>
    );
  })();
  const tabSrc = holders.length ? (
    <div className="grid gap-4 lg:grid-cols-[340px_minmax(0,1fr)]">
      <Card id="h-bs" title="Bronstructuur">
        <ul className="flex flex-col gap-1" aria-label="Bronstructuur van concessiehouder tot kapvak">{tree}</ul>
        <p className="mt-3 text-xs text-muted-foreground">H = concessiehouder · C = concessie · J = operationeel jaar/PAO · K = kapvak/AAC</p>
      </Card>
      <div ref={detailRef} tabIndex={-1} className="outline-none">{nodeDetail}</div>
    </div>
  ) : (
    <div className="rounded-lg border bg-card p-4">
      <Empty><b className="text-foreground">Nog geen bronnen</b>Leg eerst in Supply chain een ketenpartner vast met de rol Concessiehouder.
        <Button className="mt-2" onClick={() => go("sc")}>Naar Supply chain<ArrowRight aria-hidden="true" /></Button></Empty>
    </div>
  );

  /* ----- tab: kwalificatie ----- */
  /* max. validity = the first expiring mandatory document; 12 months only when no document carries a validity date */
  const maxTo = r.min?.d ?? addMonths(TODAY, 12);
  const preps = d.users.filter((u) => u.id !== me.id && ucan(d, u, "qual.prepare"));
  const hist = d.quals.filter((x) => x.sup === s.id).slice().reverse();
  const tabKw = (
    <div className="grid gap-4 lg:grid-cols-2">
      <Card id="h-op" title={<>Open punten <span className="text-sm font-normal text-muted-foreground">· {r.issues.length}</span></>}>
        {r.issues.length ? (
          <div className="flex flex-col gap-3">
            {(["alg", "sc", "src"] as const).map((t) => {
              const it = r.issues.filter((i) => i.tab === t);
              if (!it.length) return null;
              return (
                <section key={t} aria-label={`${TABNAME[t]}: ${it.length} open`}>
                  <h3 className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-muted-foreground">{TABNAME[t]} · {it.length}</h3>
                  <ul className="flex flex-col gap-1.5">
                    {it.map((i, ix) => (
                      <li key={ix} className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", i.block ? TONE.red : TONE.amber)}>
                        <span className="min-w-0 flex-1"><b>{i.m}</b>{i.sub && <span className="block text-xs">{i.sub}</span>}</span>
                        <Button size="xs" variant="outline" className="bg-background" onClick={() => gotoIssue(i)} aria-label={`Ga naar: ${i.m}${i.sub ? " – " + i.sub : ""}`}>Ga naar<ArrowRight aria-hidden="true" /></Button>
                      </li>
                    ))}
                  </ul>
                </section>
              );
            })}
          </div>
        ) : (
          <p className={cn("flex items-center gap-3 rounded-md border p-3 text-sm", TONE.green)}><Check className="size-6 shrink-0" aria-hidden="true" />
            <span><b>Geen open punten</b><span className="block">Alle gegevens, partners, bronnen en documenten zijn compleet.</span></span></p>
        )}
      </Card>
      <div className="flex flex-col gap-4">
        <Card id="h-4o" title={<span className="flex items-center gap-2"><ShieldCheck className="size-4" aria-hidden="true" />Vier-ogen-goedkeuring</span>} action={<Pill tone={QS[r.st][1]}>{QS[r.st][0]}</Pill>}>
          {r.st === "Goedgekeurd" && r.q ? (
            <div className="flex flex-col gap-3">
              <p className={cn("flex items-center gap-3 rounded-md border p-3 text-sm", TONE.green)}><Check className="size-6 shrink-0" aria-hidden="true" />
                <span><b>Goedgekeurd tot {fmt(r.q.to)}</b><span className="block">Voorbereid door {r.q.prep} · goedgekeurd door {r.q.appr} op {fmt(r.q.on)}</span></span></p>
              <p className="text-sm text-muted-foreground">Wijzig je gegevens die meetellen voor de kwalificatie, dan vervalt de goedkeuring automatisch zodra er open punten ontstaan.</p>
              <div><Button variant="outline" disabled={!can("qual.requal")} onClick={async () => {
                if (await confirm({ title: "Herkwalificatie starten?", description: "De huidige goedkeuring vervalt en de leverancier moet opnieuw worden goedgekeurd.", confirmLabel: "Starten" }))
                  commit("Herkwalificatie gestart.", (x) => ({ ...x, quals: x.quals.map((y) => (y.sup === s.id ? { ...y, current: false } : y)) }));
              }}><RotateCcw aria-hidden="true" />Herkwalificatie starten</Button></div>
            </div>
          ) : (
            <ApproveForm key={s.id + me.id} blocked={r.issues.length > 0} canApprove={can("qual.approve")} roleName={myRole?.name ?? ""} meName={me.name}
              preps={preps.map((u) => [u.name, `${u.name} (${d.uroles.find((x) => x.id === u.role)?.name})`])}
              expired={r.q && r.q.to < TODAY ? r.q.to : ""} def={maxTo} maxTo={maxTo} minDoc={r.min} minNote={r.min ? `${r.min.n} (${fmt(r.min.d)}). De goedkeuring is maximaal geldig tot deze datum.` : ""}
              onApprove={(prep, to, note) => commit(`${s.name} goedgekeurd tot ${fmt(to)}.`, (x) => ({
                ...x, quals: [...x.quals.map((y) => (y.sup === s.id ? { ...y, current: false } : y)), { id: nid("QUA-", x.quals), sup: s.id, prep, appr: me.name, on: TODAY, to, current: true, note }],
              }))} />
          )}
        </Card>
        <Card id="h-hist" title="Historie">
          {hist.length ? (
            <div className="overflow-x-auto"><Table>
              <TableCaption className="sr-only">Historie van goedkeuringen</TableCaption>
              <TableHeader><TableRow>{["ID", "Goedgekeurd", "Door", "Geldig tot", "Status"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}</TableRow></TableHeader>
              <TableBody>{hist.map((x) => (
                <TableRow key={x.id}>
                  <TableHead scope="row">{x.id}</TableHead><TableCell>{fmt(x.on)}</TableCell>
                  <TableCell>{x.appr}<span className="block text-xs text-muted-foreground">voorb. {x.prep}</span>{x.note && <span className="block text-xs text-muted-foreground">{x.note}</span>}</TableCell>
                  <TableCell>{fmt(x.to)}</TableCell>
                  <TableCell>{x.current ? (x.to >= TODAY ? <Pill tone="green">Actueel</Pill> : <Pill tone="red">Verlopen</Pill>) : <Pill tone="gray">Vervangen</Pill>}</TableCell>
                </TableRow>
              ))}</TableBody>
            </Table></div>
          ) : <p className="text-sm text-muted-foreground">Nog niet eerder gekwalificeerd.</p>}
        </Card>
      </div>
    </div>
  );

  const kwSub = r.st === "Goedgekeurd" ? "Goedgekeurd" : r.issues.length ? "Wacht op open punten" : r.st === "Verlopen" ? "Herkwalificatie nodig" : "Klaar om goed te keuren";
  const steps: [DTab, string, string, number, boolean][] = [
    ["alg", "Algemeen", by("alg") ? `${by("alg")} open` : "Compleet", by("alg"), !by("alg")],
    ["sc", "Supply chain", `${ps.length} ketenpartner(s)`, by("sc"), !by("sc")],
    ["src", "Bronnen", by("src") ? `${by("src")} open` : "Compleet", by("src"), !by("src")],
    ["kw", "Kwalificatie", kwSub, 0, r.st === "Goedgekeurd"],
  ];

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-7xl flex-col gap-4 p-4 outline-none lg:p-6">
      {state === "failed" && <p role="alert" className={cn("rounded-md border p-2 text-sm", TONE.red)}>Je laatste wijziging kon niet volledig in SharePoint worden opgeslagen. De gegevens zijn opnieuw geladen; controleer de wijziging en probeer het opnieuw.</p>}
      {state === "saving" && <p className="text-xs text-muted-foreground" aria-hidden="true">Wijzigingen opslaan…</p>}
      <nav aria-label="Kruimelpad" className="text-sm"><Link to="/" className="text-primary underline-offset-2 hover:underline">Leveranciers</Link> › {s.name}</nav>
      <div className="flex flex-wrap items-center gap-4 rounded-lg border bg-card p-4">
        <Avatar name={s.name} big />
        <div className="min-w-0 flex-1">
          <h1 className="flex flex-wrap items-center gap-2 text-2xl font-semibold tracking-tight">{s.name}{s.test && <Pill tone="gray">Testdata</Pill>}</h1>
          <p className="text-sm text-muted-foreground">{s.id} · {cName(d, s.country)}{s.city ? ` · ${s.city}` : ""}</p>
        </div>
        <dl className="flex flex-wrap gap-x-6 gap-y-2 text-sm">
          <div><dt className="text-xs text-muted-foreground">Status</dt><dd className="mt-0.5"><Pill tone={QS[r.st][1]}>{QS[r.st][0]}</Pill></dd></div>
          <div><dt className="text-xs text-muted-foreground">Open punten</dt><dd className="mt-0.5 font-semibold">{r.issues.length}</dd></div>
          <div><dt className="text-xs text-muted-foreground">Geldig tot</dt><dd className="mt-0.5 font-semibold">{r.q ? fmt(r.q.to) : "—"}</dd></div>
        </dl>
      </div>

      <div data-tour="sup-tabs" role="tablist" aria-label="Onderdelen van het leveranciersdossier" className="grid gap-2 sm:grid-cols-4">
        {steps.map(([k, l, sub, n, done], i) => (
          <button key={k} type="button" role="tab" id={`tab-${k}`} aria-selected={tab === k} aria-controls="tabpanel" onClick={() => go(k)}
            className={cn("flex items-center gap-2 rounded-lg border bg-card p-2 text-left text-sm hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", tab === k && "ring-2 ring-primary")}>
            <span className={cn("grid size-7 shrink-0 place-items-center rounded-full text-xs font-semibold", done ? "bg-emerald-600 text-white" : n ? "bg-red-600 text-white" : "bg-muted")} aria-hidden="true">{done ? "✓" : n || i + 1}</span>
            <span className="min-w-0"><span className="block font-medium">{l}</span><span className="block text-xs text-muted-foreground">{sub}</span></span>
          </button>
        ))}
      </div>

      <div id="tabpanel" role="tabpanel" aria-labelledby={`tab-${tab}`} ref={tabRef} tabIndex={-1} className="flex flex-col gap-4 outline-none">
        {{ alg: tabAlg, sc: tabSc, src: tabSrc, kw: tabKw }[tab]}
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

