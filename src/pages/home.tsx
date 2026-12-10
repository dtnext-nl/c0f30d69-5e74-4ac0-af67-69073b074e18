import { toast } from "sonner";
import { useEffect, useMemo, useState, type ReactNode } from "react";
import { Link, Navigate, useNavigate } from "react-router-dom";
import { AlertTriangle, ArrowRight, Check, Download, Eye, FileUp, Plus, Search, ShieldCheck, X } from "lucide-react";
import { PdfViewer } from "@/components/pdf-viewer";
import { MAX_FILE, kindOf, readFile, toBytes, uploadFile } from "@/data/files";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { NativeSelect, NativeSelectOption } from "@/components/ui/native-select";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Table, TableBody, TableCaption, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useRecords, type SaveState } from "@/data/sharepoint";
import { cn } from "@/lib/utils";
import { useMe } from "@/components/user-switcher";
import { LiveStatus } from "@/components/live-status";
import { SupplierWizard, toSupplier, type WizNext, type WizValues } from "@/components/supplier-wizard";
import {
  TODAY, cName, docState, fmt, nid, qualify, reqsFor, ucan,
  type Data, type DocKey, type Perm, type QStatus, type Scope, type Supplier, type Tab, type V,
} from "@/data/eudr";

/* ---------- state tones ---------- */
export const TONE = {
  green: "border-emerald-300 bg-emerald-50 text-emerald-900 dark:border-emerald-800 dark:bg-emerald-950 dark:text-emerald-200",
  amber: "border-amber-300 bg-amber-50 text-amber-900 dark:border-amber-800 dark:bg-amber-950 dark:text-amber-200",
  red: "border-red-300 bg-red-50 text-red-900 dark:border-red-800 dark:bg-red-950 dark:text-red-200",
  blue: "border-sky-300 bg-sky-50 text-sky-900 dark:border-sky-800 dark:bg-sky-950 dark:text-sky-200",
  gray: "border-zinc-300 bg-zinc-100 text-zinc-800 dark:border-zinc-700 dark:bg-zinc-800 dark:text-zinc-200",
} as const;
const DOT = { green: "bg-emerald-600", amber: "bg-amber-500", red: "bg-red-600", blue: "bg-sky-600", gray: "bg-zinc-500" } as const;
export type ToneKey = keyof typeof TONE;
export const QS: Record<QStatus, [string, ToneKey]> = {
  Concept: ["Concept", "gray"], Onvolledig: ["Onvolledig", "amber"], Gereed: ["Gereed voor goedkeuring", "blue"],
  Goedgekeurd: ["Goedgekeurd", "green"], Verlopen: ["Verlopen", "red"],
};
export const DS: Record<DocKey, [string, ToneKey]> = {
  OK: ["Goedgekeurd", "green"], "Te beoordelen": ["Te beoordelen", "amber"], Ontbreekt: ["Ontbreekt", "red"], Afgekeurd: ["Afgekeurd", "red"], Verlopen: ["Verlopen", "red"],
};
export function Pill({ tone, children }: { tone: ToneKey; children: ReactNode }) {
  return (
    <span className={cn("inline-flex items-center gap-1.5 whitespace-nowrap rounded-full border px-2 py-0.5 text-xs font-medium", TONE[tone])}>
      <span className={cn("size-1.5 rounded-full", DOT[tone])} aria-hidden="true" />
      {children}
    </span>
  );
}

/* ---------- generic form dialog ---------- */
type FieldType = "text" | "email" | "date" | "number" | "select" | "yn" | "multi" | "area" | "chk";
export interface Field { k: string; l: string; type?: FieldType; req?: boolean; opts?: [string, string][]; full?: boolean; ro?: boolean; hint?: string }
export interface FormSpec { title: string; fields: Field[]; init: V; validate: (v: V) => string | undefined; save: (v: V) => void; intro?: string; submitLabel?: string }

export function FormDialog({ spec, onClose }: { spec: FormSpec | null; onClose: () => void }) {
  const [v, setV] = useState<V>({});
  const [err, setErr] = useState("");
  const [key, setKey] = useState<FormSpec | null>(null);
  if (spec !== key) { setKey(spec); setV(spec ? { ...spec.init } : {}); setErr(""); }
  if (!spec) return null;
  const set = (k: string, val: string) => setV((o) => ({ ...o, [k]: val }));
  const submit = (e: React.FormEvent) => {
    e.preventDefault();
    const t: V = {};
    Object.entries(v).forEach(([k, x]) => (t[k] = String(x ?? "").trim()));
    const msg = spec.validate(t);
    if (msg) { setErr(msg); return; }
    spec.save(t);
    onClose();
  };
  return (
    <Dialog open onOpenChange={(o) => !o && onClose()}>
      <DialogContent className="max-h-[90vh] overflow-y-auto sm:max-w-xl">
        <DialogHeader><DialogTitle>{spec.title}</DialogTitle>{spec.intro ? <DialogDescription>{spec.intro}</DialogDescription> : <DialogDescription className="sr-only">Formulier</DialogDescription>}</DialogHeader>
        <form onSubmit={submit} noValidate className="grid gap-3 sm:grid-cols-2">
          {spec.fields.map((f) => {
            const id = "f-" + f.k;
            const lab = <Label htmlFor={id}>{f.l}{f.req ? " *" : ""}</Label>;
            const wrap = (c: ReactNode) => <div key={f.k} className={cn("grid gap-1.5", (f.full || f.type === "multi" || f.type === "area") && "sm:col-span-2")}>{c}</div>;
            if (f.type === "select" || f.type === "yn") {
              const opts = f.type === "yn" ? ([["", "— nog niet beantwoord —"], ["Ja", "Ja"], ["Nee", "Nee"]] as [string, string][]) : f.opts!;
              return wrap(<>{lab}<NativeSelect id={id} className="w-full" value={v[f.k] ?? ""} onChange={(e) => set(f.k, e.target.value)}>{opts.map(([o, l]) => <NativeSelectOption key={o} value={o}>{l}</NativeSelectOption>)}</NativeSelect></>);
            }
            if (f.type === "multi") {
              const sel = (v[f.k] ?? "").split(",").filter(Boolean);
              return wrap(
                <fieldset className="grid gap-1.5"><legend className="mb-1 text-sm font-medium">{f.l}{f.req ? " *" : ""}</legend>
                  <div className="flex flex-wrap gap-x-4 gap-y-2">
                    {f.opts!.map(([o, l]) => (
                      <label key={o} className="flex items-center gap-2 text-sm">
                        <input type="checkbox" className="size-4 accent-[var(--primary)]" checked={sel.includes(o)}
                          onChange={(e) => set(f.k, (e.target.checked ? [...sel, o] : sel.filter((x) => x !== o)).join(","))} />{l}
                      </label>))}
                  </div>
                </fieldset>);
            }
            if (f.type === "chk") return wrap(
              <label className="flex items-center gap-2 text-sm font-medium"><input id={id} type="checkbox" className="size-4 accent-[var(--primary)]" checked={v[f.k] === "1"} onChange={(e) => set(f.k, e.target.checked ? "1" : "")} />{f.l}</label>);
            if (f.type === "area") return wrap(<>{lab}<Textarea id={id} value={v[f.k] ?? ""} onChange={(e) => set(f.k, e.target.value)} /></>);
            return wrap(<>{lab}<Input id={id} type={f.type === "number" ? "text" : f.type ?? "text"} inputMode={f.type === "number" ? "decimal" : undefined} value={v[f.k] ?? ""} readOnly={f.ro} onChange={(e) => set(f.k, e.target.value)} aria-invalid={!!err || undefined} aria-describedby={[f.hint ? id + "-h" : "", err ? "form-err" : ""].filter(Boolean).join(" ") || undefined} />{f.hint && <p id={id + "-h"} className="text-xs text-muted-foreground">{f.hint}</p>}</>);
          })}
          {err && <p id="form-err" role="alert" className="flex items-start gap-2 rounded-md border border-red-300 bg-red-50 p-2 text-sm text-red-900 sm:col-span-2 dark:border-red-800 dark:bg-red-950 dark:text-red-200"><AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" />{err}</p>}
          <DialogFooter className="sm:col-span-2"><Button type="button" variant="outline" onClick={onClose}>Annuleren</Button><Button type="submit">{spec.submitLabel ?? "Opslaan"}</Button></DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  );
}

/* ---------- helpers ---------- */
/** Only active master data is selectable; a value already stored on the record stays available. */
export const activeOf = <T extends { id: string; active: boolean }>(xs: T[], keep: string[] = []) => xs.filter((x) => x.active || keep.includes(x.id));
export const countryOpts = (d: Data, ph: string, keep: string[] = []): [string, string][] => [["", ph], ...activeOf(d.countries, keep).map((c) => [c.id, c.name + (c.active ? "" : " (inactief)")] as [string, string])];
export const n2s = (n: number | null) => (n == null ? "" : String(n));
export const s2n = (s: string) => (s === "" ? null : Number(s.replace(",", ".")));
const EXT: Record<string, string[]> = { PDF: ["pdf"], GeoJSON: ["geojson", "json"], JPG: ["jpg", "jpeg"], PNG: ["png"] };
export const ini = (n: string) => n.split(/\s+/).filter(Boolean).slice(0, 2).map((w) => w[0]).join("").toUpperCase();
export function Avatar({ name, big }: { name: string; big?: boolean }) {
  return <span aria-hidden="true" className={cn("grid shrink-0 place-items-center rounded-full bg-primary/10 font-semibold text-primary", big ? "size-12 text-base" : "size-8 text-xs")}>{ini(name)}</span>;
}

export const supFields = (d: Data, cur?: Supplier): Field[] => [
  { k: "name", l: "Bedrijfsnaam", req: true, full: true }, { k: "country", l: "Land", type: "select", req: true, opts: countryOpts(d, "— kies land —", cur ? [cur.country] : []) },
  { k: "reg", l: "Registratienummer", req: true }, { k: "tax", l: "Fiscaal nummer" }, { k: "city", l: "Plaats", req: true }, { k: "address", l: "Adres", full: true },
  { k: "contact", l: "Primaire contactpersoon", req: true }, { k: "email", l: "E-mail", type: "email", req: true }, { k: "phone", l: "Telefoon" }, { k: "comp", l: "Compliance e-mail", type: "email" },
  { k: "isProducer", l: "Rechtstreekse producent", type: "yn", req: true }, { k: "ownsConc", l: "Eigen concessies", type: "yn", req: true }, { k: "processes", l: "Verwerkt hout", type: "yn", req: true },
  { k: "chainKnown", l: "Supply chain bekend", type: "yn", req: true }, { k: "geo", l: "Geolocatie beschikbaar", type: "yn", req: true },
  { k: "prod", l: "Productielanden", type: "multi", req: true, opts: activeOf(d.countries, cur?.prod).map((c) => [c.id, c.name + (c.active ? "" : " (inactief)")]) },
];
export const supFromV = (v: V, id: string): Supplier => ({
  id, name: v.name, country: v.country, reg: v.reg, tax: v.tax, address: v.address, city: v.city, contact: v.contact, email: v.email, phone: v.phone, comp: v.comp,
  prod: v.prod ? v.prod.split(",") : [], isProducer: v.isProducer as Supplier["isProducer"], ownsConc: v.ownsConc as Supplier["ownsConc"], processes: v.processes as Supplier["processes"],
  chainKnown: v.chainKnown as Supplier["chainKnown"], geo: v.geo as Supplier["geo"],
});
export const PARTS: [Tab, string, string][] = [["alg", "A", "Algemeen"], ["sc", "S", "Supply chain"], ["src", "B", "Bronnen"]];

/* ================= list page ================= */
export function HomePage() {
  const { query, data, state, update } = useRecords();
  const legacy = new URLSearchParams(window.location.search).get("sup");
  if (legacy) return <Navigate to={`/leveranciers/${encodeURIComponent(legacy)}`} replace />;
  if (query.isPending) return <div id="werkgebied" tabIndex={-1} className="p-6"><LoadingState /></div>;
  if (query.isError || !data) {
    return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <ConnectorErrorState error={query.error} connector="SharePoint" action={<Button variant="outline" onClick={() => void query.refetch()}>Opnieuw proberen</Button>} />
      </div>
    );
  }
  return <SupplierList d={data} state={state} update={update} />;
}

function SupplierList({ d, state, update }: { d: Data; state: SaveState; update: (fn: (x: Data) => Data, action?: string) => Promise<boolean> }) {
  const nav = useNavigate();
  const me = useMe(d);
  const can = (p: Perm) => ucan(d, me, p);
  const [q, setQ] = useState("");
  const [fs, setFs] = useState<QStatus | "">("");
  const [fc, setFc] = useState("");
  const [msg, setMsg] = useState("");
  const rows = useMemo(() => d.suppliers.map((s) => ({ s, r: qualify(d, s.id) })), [d]);
  const cnt = (k: QStatus) => rows.filter((x) => x.r.st === k).length;
  const ql = q.trim().toLowerCase();
  const list = rows.filter((x) => (!fs || x.r.st === fs) && (!fc || x.s.country === fc) && (!ql || (x.s.name + " " + x.s.id).toLowerCase().includes(ql)));

  const [wiz, setWiz] = useState(false);
  const newSupplier = () => setWiz(true);
  const create = async (v: WizValues, self: boolean, next: WizNext) => {
    const id = nid("SUP-", d.suppliers);
    const hr = d.roles.find((r) => r.holder && r.active);
    const ok = await update((x) => ({
      ...x, suppliers: [...x.suppliers, toSupplier(v, id)],
      partners: self && hr ? [...x.partners, { id: nid("PRT-", x.partners), sup: id, name: v.name, role: hr.id, country: v.country, reg: v.reg, no: "1", prev: "", next: "" }] : x.partners,
    }), "Leverancier aanmaken (wizard)");
    if (!ok) return false;
    setMsg(`${id} · ${v.name} aangemaakt.`);
    if (next === "new") return true;
    setWiz(false);
    const hasDoc = next === "doc" && reqsFor(d, "Leverancier", v.country, "").some((r) => r.mand);
    if (next === "doc" && !hasDoc) toast.warning("Geen verplichte leveranciersdocumenten ingesteld.");
    nav(`/leveranciers/${id}${next === "sc" ? "?tab=sc&act=partner" : hasDoc ? "?act=doc" : ""}`);
    return true;
  };

  const kpi = (k: QStatus | "", l: string, n: number) => (
    <button type="button" aria-pressed={fs === k} onClick={() => setFs(fs === k ? "" : k)}
      className={cn("flex min-w-36 flex-1 flex-col items-start rounded-lg border bg-card px-3 py-2 text-left hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", fs === k && "ring-2 ring-primary")}>
      <span className="text-xs text-muted-foreground">{l}</span><span className="text-2xl font-semibold">{n}</span>
    </button>
  );

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-7xl flex-col gap-4 p-4 outline-none lg:p-6">
      {state === "failed" && <p role="alert" className={cn("rounded-md border p-2 text-sm", TONE.red)}>Je laatste wijziging kon niet volledig in SharePoint worden opgeslagen. De gegevens zijn opnieuw geladen; controleer de wijziging en probeer het opnieuw.</p>}
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight">Leveranciers &amp; bronnen</h1>
          <p className="max-w-2xl text-sm text-muted-foreground">Kwalificeer leveranciers en hun houtbronnen volgens EUDR, van leverancier tot kapvak.</p>
        </div>
        <div className="flex flex-wrap items-end gap-3">
          <Button data-tour="new-sup" disabled={!can("sup.create")} onClick={newSupplier}><Plus aria-hidden="true" />Nieuwe leverancier</Button>
        </div>
      </div>

      <div className="flex flex-wrap gap-2" role="group" aria-label="Filter op status" data-tour="sup-kpi">
        {kpi("", "Totaal", rows.length)}{kpi("Onvolledig", "Onvolledig", cnt("Onvolledig"))}{kpi("Gereed", "Gereed voor goedkeuring", cnt("Gereed"))}
        {kpi("Goedgekeurd", "Goedgekeurd", cnt("Goedgekeurd"))}{kpi("Verlopen", "Verlopen", cnt("Verlopen"))}
      </div>

      <section aria-labelledby="h-ll" className="rounded-lg border bg-card" data-tour="sup-table">
        <h2 id="h-ll" className="sr-only">Lijst van leveranciers</h2>
        <div className="flex flex-wrap items-end gap-3 border-b p-3">
          <div className="relative min-w-64 flex-1">
            <Search className="pointer-events-none absolute left-2.5 top-2.5 size-4 text-muted-foreground" aria-hidden="true" />
            <Input type="search" aria-label="Zoeken" placeholder="Zoek op naam of ID…" className="pl-8" value={q} onChange={(e) => setQ(e.target.value)} />
          </div>
          <NativeSelect aria-label="Land" value={fc} onChange={(e) => setFc(e.target.value)}>
            <NativeSelectOption value="">Alle landen</NativeSelectOption>
            {d.countries.map((c) => <NativeSelectOption key={c.id} value={c.id}>{c.name}</NativeSelectOption>)}
          </NativeSelect>
          {fs && <Button size="sm" variant="outline" onClick={() => setFs("")}>Filter wissen: {QS[fs][0]}<X aria-hidden="true" /></Button>}
        </div>
        <div className="overflow-x-auto p-2">
          <Table>
            <TableCaption className="sr-only">Leveranciers{fs ? `, gefilterd op ${QS[fs][0]}` : ""}</TableCaption>
            <TableHeader><TableRow>{["Leverancier", "Land", "Status", "Voortgang per onderdeel", "Open punten", "Geldig tot"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}<TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
            <TableBody>
              {list.map(({ s, r }) => (
                <TableRow key={s.id} className="cursor-pointer" onClick={(e) => { if (!(e.target as HTMLElement).closest("a,button")) nav(`/leveranciers/${s.id}`); }}>
                  <TableHead scope="row">
                    <span className="flex items-center gap-2.5"><Avatar name={s.name} />
                      <span><Link to={`/leveranciers/${s.id}`} className="font-semibold text-foreground underline-offset-2 hover:underline">{s.name}</Link><span className="block text-xs font-normal text-muted-foreground">{s.id}{s.test && <> · <Pill tone="gray">Testdata</Pill></>}</span></span></span>
                  </TableHead>
                  <TableCell className="whitespace-nowrap"><span className="mr-1.5 rounded border px-1.5 py-0.5 text-xs font-medium">{s.country}</span>{cName(d, s.country)}</TableCell>
                  <TableCell><Pill tone={QS[r.st][1]}>{QS[r.st][0]}</Pill></TableCell>
                  <TableCell>
                    <span className="flex gap-1.5">
                      {PARTS.map(([t, a, l]) => {
                        const n = r.issues.filter((i) => i.tab === t).length;
                        return (
                          <span key={t} title={l} className={cn("inline-flex items-center gap-1 rounded-full border px-2 py-0.5 text-xs font-semibold", n ? TONE.red : TONE.green)}>
                            <span aria-hidden="true">{a} {n || "✓"}</span><span className="sr-only">{l}: {n ? `${n} open` : "compleet"}</span>
                          </span>
                        );
                      })}
                    </span>
                  </TableCell>
                  <TableCell className="font-semibold">{r.issues.length}</TableCell>
                  <TableCell className="whitespace-nowrap">{r.q ? fmt(r.q.to) : "—"}</TableCell>
                  <TableCell className="text-right"><Button asChild size="xs" variant="outline"><Link to={`/leveranciers/${s.id}`} aria-label={`${s.name} openen`}>Openen<ArrowRight aria-hidden="true" /></Link></Button></TableCell>
                </TableRow>
              ))}
              {!list.length && (
                <TableRow><TableCell colSpan={7} className="py-8 text-center text-muted-foreground">
                  Geen leveranciers gevonden voor dit filter.
                  <div className="mt-3"><Button disabled={!can("sup.create")} onClick={newSupplier}><Plus aria-hidden="true" />Nieuwe leverancier aanmaken</Button></div>
                </TableCell></TableRow>
              )}
            </TableBody>
          </Table>
        </div>
      </section>
      <SupplierWizard d={d} open={wiz} onClose={() => setWiz(false)} onCreate={create} canDoc={can("doc.upload")} canChain={can("chain.manage")} onOpenExisting={(id) => { setWiz(false); nav(`/leveranciers/${id}`); }} />
      <LiveStatus>{msg}</LiveStatus>
    </div>
  );
}

/* ---------- building blocks ---------- */
export function DocsBlock({ d, scope, ent, country, role, can, onUpload, onOk, onReject }: { d: Data; scope: Scope; ent: string; country: string; role: string; can: (p: Perm) => boolean; onUpload: (req: string, ent: string) => void; onOk: (id: string) => void; onReject: (id: string) => void }) {
    const [view, setView] = useState<{ file: string; fileId: string } | null>(null);
    const rs = reqsFor(d, scope, country, role);
    if (!rs.length) return <p className="text-sm text-muted-foreground">Geen documentvereisten voor deze combinatie van scope, land en rol.</p>;
    return (
      <>
      <Table>
        <TableCaption className="sr-only">Vereiste documenten</TableCaption>
        <TableHeader><TableRow><TableHead scope="col">Document</TableHead><TableHead scope="col">Bestand</TableHead><TableHead scope="col">Geldig tot</TableHead><TableHead scope="col">Status</TableHead><TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
        <TableBody>
          {rs.map((rq) => {
            const st = docState(d, rq, ent), doc = st.doc;
            return (
              <TableRow key={rq.id}>
                <TableHead scope="row" className="font-medium">{rq.name}{!rq.mand && <span className="ml-1 text-xs font-normal">(optioneel)</span>}<div className="text-xs font-normal text-muted-foreground">{rq.types.join(", ")}</div></TableHead>
                <TableCell className="max-w-48">{doc ? <>
                  {doc.fileId
                    ? <button type="button" className="inline-flex max-w-full items-center gap-1 text-left text-primary underline-offset-2 hover:underline focus-visible:outline-2 focus-visible:outline-ring" onClick={() => setView({ file: doc.file, fileId: doc.fileId })} aria-label={`${doc.file} bekijken`}><Eye className="size-3.5 shrink-0" aria-hidden="true" /><span className="truncate">{doc.file}</span></button>
                    : <span className="block truncate" title={`${doc.file} (alleen bestandsnaam vastgelegd)`}>{doc.file}</span>}
                  {doc.no && <div className="text-xs text-muted-foreground">{doc.no}</div>}</> : "—"}</TableCell>
                <TableCell>{doc?.validTo ? fmt(doc.validTo) : "—"}</TableCell>
                <TableCell><Pill tone={DS[st.k][1]}>{DS[st.k][0]}</Pill>{st.k === "Afgekeurd" && doc?.reason && <div className="mt-1 max-w-48 text-xs">{doc.reason}</div>}</TableCell>
                <TableCell className="text-right whitespace-nowrap">
                  {st.k === "Te beoordelen" && doc ? (
                    <span className="inline-flex gap-1">
                      <Button size="xs" disabled={!can("doc.review")} onClick={() => onOk(doc.id)}><Check aria-hidden="true" />Goedkeuren</Button>
                      <Button size="xs" variant="outline" disabled={!can("doc.review")} onClick={() => onReject(doc.id)}><X aria-hidden="true" />Afkeuren</Button>
                    </span>
                  ) : (
                    <Button size="xs" variant={st.k === "OK" ? "outline" : "default"} disabled={!can("doc.upload")} onClick={() => onUpload(rq.id, ent)}>
                      <FileUp aria-hidden="true" />{doc ? "Nieuwe versie" : "Uploaden"}
                    </Button>
                  )}
                </TableCell>
              </TableRow>
            );
          })}
        </TableBody>
      </Table>
      <DocViewer doc={view} onClose={() => setView(null)} />
      </>
    );
  }

export function KV({ items }: { items: [string, ReactNode][] }) {
  return (
    <dl className="grid grid-cols-[auto_1fr] gap-x-4 gap-y-1.5 text-sm">
      {items.map(([k, v]) => <div key={k} className="contents"><dt className="text-muted-foreground">{k}</dt><dd className="min-w-0 break-words">{v || "—"}</dd></div>)}
    </dl>
  );
}

export function Sec({ title, action, children }: { title: string; action?: ReactNode; children: ReactNode }) {
  return (
    <section className="border-t pt-3">
      <div className="mb-2 flex items-center justify-between gap-2"><h3 className="text-sm font-semibold">{title}</h3>{action}</div>
      {children}
    </section>
  );
}

/* ---------- approval form ---------- */
export function ApproveForm(p: { blocked: boolean; canApprove: boolean; roleName: string; meName: string; preps: [string, string][]; expired: string; def: string; maxTo: string; minNote: string; minDoc?: { d: string; n: string } | null; onApprove: (prep: string, to: string, note: string) => void }) {
  const [prep, setPrep] = useState(p.preps[0]?.[0] ?? "");
  const [to, setTo] = useState(p.def);
  const [note, setNote] = useState("");
  const [err, setErr] = useState("");
  const reasons = [
    p.blocked && "Los eerst alle open punten op.",
    !p.canApprove && `Je rol ${p.roleName} heeft niet het recht “Leverancier goedkeuren”.`,
    !p.preps.length && "Er is geen andere gebruiker met het recht “Kwalificatie voorbereiden”.",
  ].filter(Boolean) as string[];
  const submit = (e: React.FormEvent) => {
    e.preventDefault();
    if (reasons.length) return;
    if (!to || to <= TODAY) { setErr("Geldig tot moet na vandaag liggen."); return; }
    if (p.minDoc && to > p.minDoc.d) { setErr(`Geldig tot mag niet na ${fmt(p.minDoc.d)} liggen: dan verloopt het eerste document (${p.minDoc.n}).`); return; }
    if (to > p.maxTo) { setErr(`Geldig tot mag maximaal 12 maanden na vandaag liggen (uiterlijk ${fmt(p.maxTo)}).`); return; }
    setErr("");
    p.onApprove(prep, to, note.trim());
  };
  return (
    <form onSubmit={submit} className="grid gap-3 sm:grid-cols-2">
      {p.expired && <p className={cn("rounded-md border p-2 text-sm sm:col-span-2", TONE.red)}>Vorige goedkeuring verlopen op {fmt(p.expired)}: herkwalificatie vereist.</p>}
      <div className="grid gap-1.5"><Label htmlFor="ap-prep">Voorbereid door *</Label>
        <NativeSelect id="ap-prep" className="w-full" value={prep} onChange={(e) => setPrep(e.target.value)} disabled={!p.preps.length}>
          {p.preps.length ? p.preps.map(([v, l]) => <NativeSelectOption key={v} value={v}>{l}</NativeSelectOption>) : <NativeSelectOption value="">— geen andere gebruiker —</NativeSelectOption>}
        </NativeSelect></div>
      <div className="grid gap-1.5"><Label htmlFor="ap-by">Goedgekeurd door</Label><Input id="ap-by" readOnly value={p.meName} /></div>
      <div className="grid gap-1.5"><Label htmlFor="ap-to">Geldig tot * (max. {fmt(p.maxTo)})</Label><Input id="ap-to" type="date" min={TODAY} max={p.maxTo} value={to} onChange={(e) => setTo(e.target.value)} aria-invalid={!!err || undefined} aria-describedby={err ? "ap-err" : undefined} /></div>
      <div className="grid gap-1.5"><Label htmlFor="ap-note">Opmerking</Label><Input id="ap-note" value={note} onChange={(e) => setNote(e.target.value)} /></div>
      {p.minNote && <p className="text-xs text-muted-foreground sm:col-span-2">Eerst vervallende document: {p.minNote}</p>}
      {err && <p id="ap-err" role="alert" className="text-sm text-red-700 sm:col-span-2 dark:text-red-400">{err}</p>}
      <div className="flex flex-wrap items-center gap-3 sm:col-span-2">
        <Button type="submit" disabled={reasons.length > 0} aria-describedby={reasons.length ? "ap-why" : undefined}><ShieldCheck aria-hidden="true" />Leverancier goedkeuren</Button>
        {reasons.length > 0 && <p id="ap-why" className="text-sm">{reasons.join(" ")}</p>}
      </div>
    </form>
  );
}

/* ---------- upload & reject dialogs ---------- */
export function UploadDialog({ d, target, onClose, onSave }: { d: Data; target: { req: string; ent: string } | null; onClose: () => void; onSave: (file: string, no: string, validTo: string, fileId: string) => void }) {
  const [file, setFile] = useState<File | null>(null);
  const [no, setNo] = useState("");
  const [to, setTo] = useState("");
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);
  const [key, setKey] = useState<typeof target>(null);
  if (target !== key) { setKey(target); setFile(null); setNo(""); setTo(""); setErr(""); setBusy(false); }
  if (!target) return null;
  const rq = d.reqs.find((x) => x.id === target.req)!;
  const allowed = rq.types.flatMap((t) => EXT[t] ?? [t.toLowerCase()]);
  const submit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (busy) return;
    const ext = file?.name.split(".").pop()?.toLowerCase() ?? "";
    if (!file) return setErr("Kies een bestand.");
    if (!allowed.includes(ext)) return setErr(`Bestandstype niet toegestaan. Toegestaan: ${rq.types.join(", ")}.`);
    if (!file.size) return setErr("Het bestand is leeg.");
    if (file.size > MAX_FILE) return setErr("Het bestand is groter dan 25 MB.");
    if (rq.valReq && !to) return setErr("Geldig tot is verplicht voor dit document.");
    if (to && to < TODAY) return setErr("Geldig tot ligt in het verleden.");
    setErr(""); setBusy(true);
    const up = await uploadFile(file).catch(() => null);
    setBusy(false);
    if (!up) return setErr("Het bestand kon niet in SharePoint worden opgeslagen. Controleer je verbinding en probeer het opnieuw.");
    onSave(file.name, no.trim(), to, up.id);
    onClose();
  };
  return (
    <Dialog open onOpenChange={(o) => !o && !busy && onClose()}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader><DialogTitle>{rq.name} uploaden</DialogTitle><DialogDescription>Toegestaan: {rq.types.join(", ")} · max. 25 MB{rq.valReq ? " · geldigheidsdatum verplicht" : ""}. Het bestand wordt opgeslagen in SharePoint.</DialogDescription></DialogHeader>
        <form onSubmit={(e) => void submit(e)} noValidate className="grid gap-3" aria-busy={busy}>
          <div className="grid gap-1.5">
            <span className="text-sm font-medium" id="up-file-l">Bestand *</span>
            <label className="flex cursor-pointer items-center gap-2 rounded-md border border-dashed px-3 py-3 text-sm hover:bg-muted focus-within:outline-2 focus-within:outline-ring">
              <FileUp className="size-4" aria-hidden="true" />{file ? `${file.name} (${(file.size / 1024).toLocaleString("nl-NL", { maximumFractionDigits: 0 })} kB)` : "Kies bestand"}
              <input type="file" className="sr-only" aria-labelledby="up-file-l" accept={allowed.map((x) => "." + x).join(",")} onChange={(e) => setFile(e.target.files?.[0] ?? null)} />
            </label>
          </div>
          <div className="grid gap-1.5"><Label htmlFor="up-no">Documentnummer</Label><Input id="up-no" value={no} onChange={(e) => setNo(e.target.value)} /></div>
          <div className="grid gap-1.5"><Label htmlFor="up-to">Geldig tot{rq.valReq ? " *" : ""}</Label><Input id="up-to" type="date" min={TODAY} value={to} onChange={(e) => setTo(e.target.value)} /></div>
          {err && <p role="alert" className="text-sm text-red-700 dark:text-red-400">{err}</p>}
          {busy && <p role="status" className="text-sm text-muted-foreground">Bestand wordt opgeslagen in SharePoint…</p>}
          <DialogFooter><Button type="button" variant="outline" onClick={onClose} disabled={busy}>Annuleren</Button><Button type="submit" disabled={busy}>{busy ? "Uploaden…" : "Uploaden"}</Button></DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  );
}

/* ---------- view a stored document ---------- */
export function DocViewer({ doc, onClose }: { doc: { file: string; fileId: string } | null; onClose: () => void }) {
  const [state, setState] = useState<{ id: string; st: "loading" | "ok" | "err"; raw?: unknown; bytes?: Uint8Array | null }>({ id: "", st: "loading" });
  const kind = doc ? kindOf(doc.file) : "other";
  const load = async (id: string) => {
    setState({ id, st: "loading" });
    const raw = await readFile(id).catch(() => null);
    setState(raw == null ? { id, st: "err" } : { id, st: "ok", raw, bytes: toBytes(raw) });
  };
  const fid = doc && kind !== "pdf" ? doc.fileId : "";
  useEffect(() => { if (fid) void load(fid); }, [fid]); // eslint-disable-line react-hooks/exhaustive-deps
  if (!doc) return null;
  const download = (bytes: Uint8Array) => {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([bytes as BlobPart]));
    a.download = doc.file;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  };
  const img = kind === "img" && state.bytes ? `data:image/${doc.file.toLowerCase().endsWith(".png") ? "png" : "jpeg"};base64,${btoa(Array.from(state.bytes, (c) => String.fromCharCode(c)).join(""))}` : "";
  const text = kind === "json" && state.bytes ? new TextDecoder().decode(state.bytes).slice(0, 20000) : "";
  return (
    <Dialog open onOpenChange={(o) => !o && onClose()}>
      <DialogContent className="max-h-[92vh] overflow-y-auto sm:max-w-4xl">
        <DialogHeader><DialogTitle className="break-all">{doc.file}</DialogTitle><DialogDescription>Opgeslagen in SharePoint › Documenten › EUDR-documenten</DialogDescription></DialogHeader>
        {kind === "pdf" ? (
          <div className="h-[70vh]">
            <PdfViewer key={doc.fileId} title={doc.file} loadPdf={async () => {
              const res = await readFile(doc.fileId);
              if (res == null) { console.error("PDF load failed"); return { success: false, data: null }; }
              return { success: true, data: res };
            }} />
          </div>
        ) : state.st === "loading" ? <p role="status" className="py-8 text-center text-sm text-muted-foreground">Bestand laden…</p>
          : state.st === "err" || !state.bytes ? (
            <div role="alert" className={cn("flex flex-wrap items-center gap-3 rounded-md border p-3 text-sm", TONE.red)}>Het bestand kon niet worden geladen.<Button size="sm" variant="outline" className="bg-background" onClick={() => void load(doc.fileId)}>Opnieuw proberen</Button></div>
          ) : (
            <div className="flex flex-col gap-3">
              {img && <img src={img} alt={`Inhoud van ${doc.file}`} className="mx-auto max-h-[65vh] rounded border object-contain" />}
              {text && <pre className="max-h-[60vh] overflow-auto rounded border bg-muted p-3 text-xs">{text}</pre>}
              {!img && !text && <p className="text-sm text-muted-foreground">Dit bestandstype kan niet in de app worden getoond. Download het bestand om het te openen.</p>}
              <div><Button variant="outline" onClick={() => download(state.bytes!)}><Download aria-hidden="true" />Downloaden</Button></div>
            </div>
          )}
        <DialogFooter><Button variant="outline" onClick={onClose}>Sluiten</Button></DialogFooter>
      </DialogContent>
    </Dialog>
  );
}

export function RejectDialog({ open, onClose, onSave }: { open: boolean; onClose: () => void; onSave: (reason: string) => void }) {
  const [reason, setReason] = useState("");
  const [was, setWas] = useState(false);
  if (open !== was) { setWas(open); setReason(""); }
  if (!open) return null;
  const ok = reason.trim().length > 0;
  return (
    <Dialog open onOpenChange={(o) => !o && onClose()}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader><DialogTitle>Document afkeuren</DialogTitle><DialogDescription className="sr-only">Reden van afkeuring</DialogDescription></DialogHeader>
        <form onSubmit={(e) => { e.preventDefault(); if (!ok) return; onSave(reason.trim()); onClose(); }} className="grid gap-3">
          <div className="grid gap-1.5"><Label htmlFor="rej">Reden *</Label><Textarea id="rej" value={reason} onChange={(e) => setReason(e.target.value)} aria-describedby="rej-h" /><p id="rej-h" className="text-xs text-muted-foreground">Een reden is verplicht.</p></div>
          <DialogFooter><Button type="button" variant="outline" onClick={onClose}>Annuleren</Button><Button type="submit" variant="destructive" disabled={!ok}>Afkeuren</Button></DialogFooter>
        </form>
      </DialogContent>
    </Dialog>
  );
}
