import { useRef, useState, type ReactNode } from "react";
import { AlertTriangle, Building2, DatabaseZap, Loader2, Pencil, Plus, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Switch } from "@/components/ui/switch";
import { Table, TableBody, TableCaption, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { LiveStatus } from "@/components/live-status";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useConfirm } from "@/hooks/use-confirm";
import { useAudit, usePurgeTestAudit, useRecords, type Progress, type SaveState, type UpdateOpts } from "@/data/sharepoint";
import type { AuditDraft } from "@/data/audit";
import { buildTestData, keptMaster, removeTestData, testSummary } from "@/data/testdata";
import { toast } from "sonner";
import { useMe } from "@/components/user-switcher";
import { cn } from "@/lib/utils";
import {
  COMPANY_ID, FILE_TYPES, PERM_LABEL, companyOf, valCompany, SCOPES, cName, masterUsed, nid, rName, ucan, valCountry, valReq, valRole, valSpecies,
  type ChainRole, type Company, type Country, type Data, type MasterKey, type Req, type Scope, type Species, type V,
} from "@/data/eudr";
import { FormDialog, KV, Pill, TONE, type Field, type FormSpec } from "@/pages/home";

const b = (x: boolean) => (x ? "1" : "");
const YesNo = ({ v }: { v: boolean }) => <Pill tone={v ? "green" : "gray"}>{v ? "Ja" : "Nee"}</Pill>;
const Active = ({ v }: { v: boolean }) => <Pill tone={v ? "green" : "gray"}>{v ? "Actief" : "Inactief"}</Pill>;

type TabKey = MasterKey | "company";
const META: Record<MasterKey, { t: string; one: string; d: string }> = {
  countries: { t: "Landen", one: "land", d: "Landen voor leveranciers, ketenpartners, concessies en documentvereisten." },
  species: { t: "Houtsoorten", one: "houtsoort", d: "Houtsoorten met wetenschappelijke naam en CN-code. Alleen actieve soorten zijn te koppelen aan een kapvak." },
  roles: { t: "Ketenpartnerrollen", one: "rol", d: "Rollen in de keten. Concessiehouder bepaalt of een partner concessies kan hebben. Per rol stel je in of de voorgaande ketenpartner (begin van de keten) of de opvolgende ketenpartner (laatste schakel naar de afnemer) leeg mag zijn." },
  reqs: { t: "Documentvereisten", one: "documentvereiste", d: "Welke documenten verplicht zijn per scope, land en (optioneel) rol. Een lege landwaarde geldt voor alle landen." },
};

export function StamdataPage() {
  const { query, data, state, update } = useRecords();
  if (query.isPending) return <div id="werkgebied" tabIndex={-1} className="p-6"><LoadingState /></div>;
  if (query.isError || !data) {
    return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <ConnectorErrorState error={query.error} connector="SharePoint" action={<Button variant="outline" onClick={() => void query.refetch()}>Opnieuw proberen</Button>} />
      </div>
    );
  }
  return <Beheer d={data} state={state} update={update} />;
}

type Upd = (fn: (x: Data) => Data, action?: string, opts?: UpdateOpts) => Promise<boolean>;
function Beheer({ d, state, update }: { d: Data; state: SaveState; update: Upd }) {
  const confirm = useConfirm();
  const [tab, setTab] = useState<TabKey>("company");
  const [form, setForm] = useState<FormSpec | null>(null);
  const [blocked, setBlocked] = useState<{ k: MasterKey; msg: string } | null>(null);
  const [live, setLive] = useState({ n: 0, m: "" });
  const headRef = useRef<HTMLHeadingElement>(null);

  const me = useMe(d);
  const myRole = d.uroles.find((r) => r.id === me?.role);
  const may = ucan(d, me, "adm.master");
  const commit = (msg: string, fn: (x: Data) => Data) => { void update(fn, msg).then((ok) => { if (ok) setLive((o) => ({ n: o.n + 1, m: msg })); }); };

  /* ----- per type: fields, init, mapping ----- */
  const fieldsFor = (k: MasterKey, editing: boolean): Field[] => {
    if (k === "countries") return [
      { k: "id", l: "ISO-code (2 letters)", req: true, ro: editing, hint: editing ? "De ISO-code kan niet worden gewijzigd." : "Bijvoorbeeld CM voor Kameroen." },
      { k: "name", l: "Land", req: true }, { k: "active", l: "Actief", type: "chk" },
    ];
    if (k === "species") return [
      { k: "trade", l: "Handelsnaam", req: true }, { k: "sci", l: "Wetenschappelijke naam", req: true },
      { k: "cn", l: "CN-code", req: true, hint: "Formaat ####.##, bijvoorbeeld 4407.29." }, { k: "active", l: "Actief", type: "chk" },
    ];
    if (k === "roles") return [
      { k: "name", l: "Rol", req: true, full: true }, { k: "holder", l: "Kenmerk Concessiehouder", type: "chk" },
      { k: "noPrev", l: "Voorgaande ketenpartner mag leeg zijn (begin van de keten)", type: "chk", full: true },
      { k: "noNext", l: "Opvolgende ketenpartner mag leeg zijn (levert aan de afnemer)", type: "chk", full: true },
      { k: "active", l: "Actief", type: "chk" },
    ];
    return [
      { k: "name", l: "Documentnaam", req: true, full: true },
      { k: "scope", l: "Scope", type: "select", req: true, opts: [["", "— kies scope —"], ...SCOPES.map((x) => [x, x] as [string, string])] },
      { k: "country", l: "Land", type: "select", opts: [["", "Alle landen"], ...d.countries.filter((c) => c.active).map((c) => [c.id, c.name] as [string, string])] },
      { k: "role", l: "Rol (alleen bij Ketenpartner)", type: "select", opts: [["", "—"], ...d.roles.filter((x) => x.active).map((x) => [x.id, x.name] as [string, string])] },
      { k: "types", l: "Toegestane bestandstypes", type: "multi", req: true, opts: FILE_TYPES.map((x) => [x, x] as [string, string]) },
      { k: "mand", l: "Verplicht", type: "chk" }, { k: "valReq", l: "Geldigheidsdatum vereist", type: "chk" }, { k: "active", l: "Actief", type: "chk" },
    ];
  };
  const toV = (k: MasterKey, r: Country | Species | ChainRole | Req | null): V => {
    if (!r) {
      if (k === "reqs") return { scope: "", country: "", role: "", types: "PDF", mand: "1", valReq: "", active: "1" };
      return { active: "1" };
    }
    if (k === "countries") { const x = r as Country; return { id: x.id, name: x.name, active: b(x.active) }; }
    if (k === "species") { const x = r as Species; return { trade: x.trade, sci: x.sci, cn: x.cn, active: b(x.active) }; }
    if (k === "roles") { const x = r as ChainRole; return { name: x.name, holder: b(x.holder), noPrev: b(x.noPrev), noNext: b(x.noNext), active: b(x.active) }; }
    const x = r as Req;
    return { name: x.name, scope: x.scope, country: x.country, role: x.role, types: x.types.join(","), mand: b(x.mand), valReq: b(x.valReq), active: b(x.active) };
  };
  const validate = (k: MasterKey, v: V, id: string | null) =>
    k === "countries" ? valCountry(d, v, id) : k === "species" ? valSpecies(d, v, id) : k === "roles" ? valRole(d, v, id) : valReq(d, v, id);

  const save = (k: MasterKey, v: V, id: string | null) => {
    const on = v.active === "1";
    const label = META[k].one;
    const done = id ? `${label[0].toUpperCase() + label.slice(1)} opgeslagen.` : `${label[0].toUpperCase() + label.slice(1)} toegevoegd.`;
    if (k === "countries") {
      const rec: Country = { id: id ?? v.id.toUpperCase(), name: v.name, active: on };
      commit(done, (x) => ({ ...x, countries: id ? x.countries.map((y) => (y.id === id ? rec : y)) : [...x.countries, rec] }));
    } else if (k === "species") {
      const rec: Species = { id: id ?? nid("SPC-", d.species), trade: v.trade, sci: v.sci, cn: v.cn, active: on };
      commit(done, (x) => ({ ...x, species: id ? x.species.map((y) => (y.id === id ? rec : y)) : [...x.species, rec] }));
    } else if (k === "roles") {
      const rec: ChainRole = { id: id ?? nid("ROL-", d.roles), name: v.name, holder: v.holder === "1", noPrev: v.noPrev === "1", noNext: v.noNext === "1", active: on };
      commit(done, (x) => ({ ...x, roles: id ? x.roles.map((y) => (y.id === id ? rec : y)) : [...x.roles, rec] }));
    } else {
      const rec: Req = {
        id: id ?? nid("REQ-", d.reqs), name: v.name, scope: v.scope as Scope, country: v.country ?? "", role: v.scope === "Ketenpartner" ? v.role ?? "" : "",
        mand: v.mand === "1", valReq: v.valReq === "1", types: (v.types ?? "").split(",").filter(Boolean), active: on,
      };
      commit(done, (x) => ({ ...x, reqs: id ? x.reqs.map((y) => (y.id === id ? rec : y)) : [...x.reqs, rec] }));
    }
  };

  /* ----- bedrijfsgegevens (één record) ----- */
  const co = companyOf(d);
  const COMPANY_FIELDS: Field[] = [
    { k: "name", l: "Bedrijfsnaam", req: true, full: true, hint: "Wordt in de app getoond als afnemer in de handelsketen en zendingroute." },
    { k: "address", l: "Adres", full: true }, { k: "postal", l: "Postcode" }, { k: "city", l: "Plaats" }, { k: "country", l: "Land", hint: "Bijvoorbeeld Nederland." },
    { k: "reg", l: "KvK-nummer" }, { k: "vat", l: "Btw-nummer" }, { k: "eori", l: "EORI-nummer", hint: "Nodig voor de due-diligenceverklaring in TRACES." },
    { k: "contact", l: "Contactpersoon EUDR" }, { k: "email", l: "E-mail" }, { k: "phone", l: "Telefoon" }, { k: "web", l: "Website" },
  ];
  const openCompany = () => {
    if (!may) return;
    const c = co;
    setForm({
      title: "Bedrijfsgegevens wijzigen", fields: COMPANY_FIELDS,
      init: c ? { name: c.name, address: c.address, postal: c.postal, city: c.city, country: c.country, reg: c.reg, vat: c.vat, eori: c.eori, contact: c.contact, email: c.email, phone: c.phone, web: c.web } : {},
      validate: (v) => valCompany(v) ?? undefined,
      save: (v) => {
        const t = (x?: string) => (x ?? "").trim();
        const rec: Company = { id: c?.id ?? COMPANY_ID, name: t(v.name), address: t(v.address), postal: t(v.postal).toUpperCase(), city: t(v.city), country: t(v.country),
          reg: t(v.reg), vat: t(v.vat).toUpperCase(), eori: t(v.eori).replace(/\s/g, "").toUpperCase(), contact: t(v.contact), email: t(v.email), phone: t(v.phone), web: t(v.web), markTest: c?.markTest ?? false };
        commit("Bedrijfsgegevens opgeslagen.", (x) => ({ ...x, company: x.company.some((y) => y.id === rec.id) ? x.company.map((y) => (y.id === rec.id ? rec : y)) : [...x.company, rec] }));
      },
    });
  };

  const open = (k: MasterKey, r: Country | Species | ChainRole | Req | null) => {
    if (!may) return;
    setBlocked(null);
    const id = r?.id ?? null;
    setForm({
      title: (r ? "Wijzigen · " : "Nieuw · ") + META[k].t, fields: fieldsFor(k, !!r), init: toV(k, r),
      validate: (v) => validate(k, v, id), save: (v) => save(k, v, id),
    });
  };

  const remove = async (k: MasterKey, id: string, name: string) => {
    if (!may) return;
    const used = masterUsed(d, k, id);
    if (used) { setBlocked({ k, msg: `${name} kan niet worden verwijderd. ${used} Zet het record op inactief in plaats van verwijderen.` }); return; }
    if (k === "roles") {
      const r = d.roles.find((x) => x.id === id);
      if (r?.holder && r.active && !d.roles.some((x) => x.id !== id && x.holder && x.active)) {
        setBlocked({ k, msg: "Er moet minimaal één actieve rol met kenmerk Concessiehouder blijven." }); return;
      }
    }
    const ok = await confirm({ title: `${name} verwijderen?`, description: "Dit record wordt definitief uit de stamdata verwijderd.", confirmLabel: "Verwijderen", destructive: true });
    if (!ok) return;
    setBlocked(null);
    headRef.current?.focus();
    commit(`${name} verwijderd.`, (x) => ({ ...x, [k]: (x[k] as { id: string }[]).filter((y) => y.id !== id) }));
  };

  const actions = (k: MasterKey, r: Country | Species | ChainRole | Req, name: string) => (
    <div className="flex justify-end gap-1">
      <Button size="icon-sm" variant="ghost" disabled={!may} aria-label={`${name} wijzigen`} onClick={() => open(k, r)}><Pencil aria-hidden="true" /></Button>
      <Button size="icon-sm" variant="ghost" disabled={!may} aria-label={`${name} verwijderen`} onClick={() => void remove(k, r.id, name)}><Trash2 aria-hidden="true" /></Button>
    </div>
  );

  const card = (k: MasterKey, count: number, head: string[], body: ReactNode) => (
    <section aria-labelledby={`h-${k}`} className="rounded-lg border bg-card">
      <div className="flex flex-wrap items-center gap-3 border-b p-4">
        <div className="min-w-0 flex-1">
          <h2 id={`h-${k}`} className="font-semibold">{META[k].t} <span className="text-sm font-normal text-muted-foreground">· {count} records</span></h2>
          <p className="text-sm text-muted-foreground">{META[k].d}</p>
        </div>
        <Button size="sm" disabled={!may} onClick={() => open(k, null)}><Plus aria-hidden="true" />Nieuw record</Button>
      </div>
      {blocked?.k === k && (
        <p role="alert" className={cn("m-4 mb-0 flex items-start gap-2 rounded-md border p-2 text-sm", TONE.amber)}><AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" />{blocked.msg}</p>
      )}
      <div className="overflow-x-auto p-2">
        <Table>
          <TableCaption className="sr-only">{META[k].t}</TableCaption>
          <TableHeader><TableRow>{head.map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}<TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
          <TableBody>{count ? body : <TableRow><TableCell colSpan={head.length + 1} className="py-6 text-center text-muted-foreground">Nog geen records.</TableCell></TableRow>}</TableBody>
        </Table>
      </div>
    </section>
  );

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-6xl flex-col gap-4 p-4 outline-none lg:p-6">
      {state === "failed" && <p role="alert" className={cn("rounded-md border p-2 text-sm", TONE.red)}>Je laatste wijziging kon niet volledig in SharePoint worden opgeslagen. De gegevens zijn opnieuw geladen; controleer de wijziging en probeer het opnieuw.</p>}
      {state === "saving" && <p className="text-xs text-muted-foreground" aria-hidden="true">Wijzigingen opslaan…</p>}

      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <p className="text-xs text-muted-foreground">Beheer</p>
          <h1 ref={headRef} tabIndex={-1} className="text-2xl font-semibold tracking-tight outline-none">Stamdata</h1>
          <p className="text-sm text-muted-foreground">Referentiegegevens die de kwalificatieregels en keuzelijsten van de app bepalen.</p>
        </div>
      </div>

      {!may && (
        <p className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", TONE.amber)}>
          <AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" />
          <span>Je rol <b>{myRole?.name ?? "—"}</b> heeft niet het recht <b>{PERM_LABEL["adm.master"]}</b>. Je kunt de stamdata alleen inzien. Vraag de applicatiebeheerder om dit recht als je stamdata moet beheren.</span>
        </p>
      )}

      <Tabs value={tab} onValueChange={(v) => { setTab(v as TabKey); setBlocked(null); }}>
        <TabsList className="flex-wrap" data-tour="master-tabs">
          <TabsTrigger value="company">Bedrijfsgegevens</TabsTrigger>
          {(Object.keys(META) as MasterKey[]).map((k) => <TabsTrigger key={k} value={k}>{META[k].t} <span className="text-muted-foreground">({d[k].length})</span></TabsTrigger>)}
        </TabsList>

        <TabsContent value="company">
          <section aria-labelledby="h-company" className="rounded-lg border bg-card">
            <div className="flex flex-wrap items-center gap-3 border-b p-4">
              <Building2 className="size-5 text-muted-foreground" aria-hidden="true" />
              <div className="min-w-0 flex-1">
                <h2 id="h-company" className="font-semibold">Bedrijfsgegevens</h2>
                <p className="text-sm text-muted-foreground">Gegevens van het eigen bedrijf dat deze app gebruikt. De bedrijfsnaam verschijnt als afnemer in de handelsketen van leveranciers en in de route van zendingen.</p>
              </div>
              <Button size="sm" disabled={!may} onClick={openCompany}><Pencil aria-hidden="true" />{co ? "Wijzigen" : "Vastleggen"}</Button>
            </div>
            <div className="p-4">
              {co ? (
                <div className="grid gap-6 md:grid-cols-2">
                  <KV items={[["Bedrijfsnaam", <b key="n">{co.name}</b>], ["Adres", co.address], ["Postcode en plaats", [co.postal, co.city].filter(Boolean).join(" ")], ["Land", co.country], ["Website", co.web]]} />
                  <KV items={[["KvK-nummer", co.reg], ["Btw-nummer", co.vat], ["EORI-nummer", co.eori], ["Contactpersoon EUDR", co.contact], ["E-mail", co.email], ["Telefoon", co.phone]]} />
                </div>
              ) : (
                <p className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", TONE.amber)}>
                  <AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" />
                  <span>Er zijn nog geen bedrijfsgegevens vastgelegd. De app toont nu &ldquo;Eigen bedrijf&rdquo; als afnemer. Kies Vastleggen om de bedrijfsnaam in te voeren.</span>
                </p>
              )}
            </div>
          </section>
          <TestDataBlock d={d} may={may} update={update} />
        </TabsContent>

        <TabsContent value="countries">
          {card("countries", d.countries.length, ["ISO-code", "Land", "Status"], d.countries.map((r) => (
            <TableRow key={r.id}>
              <TableCell><span className="rounded border px-1.5 py-0.5 font-mono text-xs">{r.id}</span></TableCell>
              <TableHead scope="row" className="font-medium">{r.name}</TableHead>
              <TableCell><Active v={r.active} /></TableCell>
              <TableCell>{actions("countries", r, r.name)}</TableCell>
            </TableRow>
          )))}
        </TabsContent>

        <TabsContent value="species">
          {card("species", d.species.length, ["Handelsnaam", "Wetenschappelijke naam", "CN-code", "Status"], d.species.map((r) => (
            <TableRow key={r.id}>
              <TableHead scope="row" className="font-medium">{r.trade}</TableHead>
              <TableCell className="italic">{r.sci}</TableCell>
              <TableCell>{r.cn || "—"}</TableCell>
              <TableCell><Active v={r.active} /></TableCell>
              <TableCell>{actions("species", r, r.trade)}</TableCell>
            </TableRow>
          )))}
        </TabsContent>

        <TabsContent value="roles">
          {card("roles", d.roles.length, ["Rol", "Concessiehouder", "Voorganger mag leeg", "Opvolger mag leeg", "Status"], d.roles.map((r) => (
            <TableRow key={r.id}>
              <TableHead scope="row" className="font-medium">{r.name}</TableHead>
              <TableCell><YesNo v={r.holder} /></TableCell>
              <TableCell><YesNo v={r.noPrev} /></TableCell>
              <TableCell><YesNo v={r.noNext} /></TableCell>
              <TableCell><Active v={r.active} /></TableCell>
              <TableCell>{actions("roles", r, r.name)}</TableCell>
            </TableRow>
          )))}
        </TabsContent>

        <TabsContent value="reqs">
          {card("reqs", d.reqs.length, ["Document", "Scope", "Land", "Rol", "Verplicht", "Geldigheid", "Types", "Status"], d.reqs.map((r) => (
            <TableRow key={r.id}>
              <TableHead scope="row" className="font-medium">{r.name}</TableHead>
              <TableCell><span className="rounded border px-1.5 py-0.5 text-xs">{r.scope}</span></TableCell>
              <TableCell>{r.country ? cName(d, r.country) : "Alle"}</TableCell>
              <TableCell>{r.role ? rName(d, r.role) : "—"}</TableCell>
              <TableCell><YesNo v={r.mand} /></TableCell>
              <TableCell><YesNo v={r.valReq} /></TableCell>
              <TableCell>{r.types.join(", ")}</TableCell>
              <TableCell><Active v={r.active} /></TableCell>
              <TableCell>{actions("reqs", r, r.name)}</TableCell>
            </TableRow>
          )))}
          <p className="mt-2 text-xs text-muted-foreground">Is er zowel een algemene als een specifieke regel? Dan gelden beide. Inactieve vereisten tellen niet mee in de kwalificatie.</p>
        </TabsContent>
      </Tabs>

      <FormDialog spec={form} onClose={() => setForm(null)} />
      <LiveStatus>{live.n ? `${live.m} Wijziging ${live.n} opgeslagen.` : ""}</LiveStatus>
    </div>
  );
}

/* ---------- demo/test data ---------- */
const sys = (action: string, label: string, test: boolean): AuditDraft[] => [{ action, type: "Systeem", coll: "", rid: "", label, changes: [], test }];
const sumTxt = (m: Record<string, number>) => Object.entries(m).map(([k, n]) => `${n} ${k.toLowerCase()}`).join(", ");

function TestDataBlock({ d, may, update }: { d: Data; may: boolean; update: Upd }) {
  const confirm = useConfirm();
  const [busy, setBusy] = useState<{ what: string; done: number; total: number } | null>(null);
  const t = testSummary(d);
  const audit = useAudit();
  const purge = usePurgeTestAudit();
  const auditN = (audit.data ?? []).filter((e) => e.test).length;
  const kept = keptMaster(d);
  const has = t.records - kept > 0 || auditN > 0;
  const co = companyOf(d);
  const markOn = !!co?.markTest;
  const setMark = async (on: boolean) => {
    if (!co) return;
    const saved = await update((x) => ({ ...x, company: x.company.map((y) => (y.id === co.id ? { ...y, markTest: on } : y)) }), on ? "Nieuwe data kenmerken als testdata ingeschakeld" : "Nieuwe data kenmerken als testdata uitgeschakeld");
    if (saved) toast.success(on ? "Nieuwe leveranciers, bronnen en zendingen krijgen nu het kenmerk Testdata." : "Nieuwe data krijgt geen kenmerk Testdata meer.");
    else toast.error("De instelling kon niet worden opgeslagen.");
  };
  const progress = (what: string): Progress => (done, total) => setBusy({ what, done, total });

  const fill = async () => {
    let pre;
    try { pre = buildTestData(d); } catch (e) { toast.error(e instanceof Error ? e.message : "Testdata kon niet worden opgebouwd."); return; }
    const ok = await confirm({
      title: "Systeem vullen met testdata?",
      description: `Er worden 20 leveranciers met ketenpartners, concessies, kapvakken en documenten en 15 zendingen toegevoegd. Leveranciers: 10 goedgekeurd, 5 onvolledig (elk met een andere reden), 2 gereed voor goedkeuring en 3 verlopen. Zendingen: 5 vrijgegeven, 5 gereed voor vrijgave, 2 onvolledig en 3 geblokkeerd. Ontbrekende stamdata die de set nodig heeft (landen, houtsoorten, ketenpartnerrollen en documentvereisten) wordt er ook bij aangemaakt. Alle nieuwe records en de bijbehorende auditregels krijgen het kenmerk Testdata.${t.suppliers ? " Er staat al testdata in het systeem; deze set komt er als extra set bij, met een volgnummer achter de namen." : ""} Bestaande gegevens blijven ongewijzigd. Het opslaan kan enkele minuten duren.`,
      confirmLabel: "Testdata toevoegen",
    });
    if (!ok) return;
    setBusy({ what: "Testdata toevoegen", done: 0, total: 0 });
    const saved = await update((x) => buildTestData(x).data, "Testdata toegevoegd", { audit: sys("Testdata toegevoegd", "20 leveranciers en 15 zendingen", true), progress: progress("Testdata toevoegen"), perm: "adm.master" });
    setBusy(null);
    if (saved) toast.success(`Testdata toegevoegd. Leveranciers: ${sumTxt(pre.sup)}. Zendingen: ${sumTxt(pre.ship)}.`);
    else toast.error("Niet alle testdata kon worden opgeslagen. Probeer Testdata verwijderen en daarna opnieuw toevoegen.");
  };

  const clear = async () => {
    const ok = await confirm({
      title: "Testdata verwijderen?",
      description: `Alle records met het kenmerk Testdata worden definitief verwijderd: ${t.records - kept} records (waaronder ${t.suppliers} leveranciers en ${t.shipments} zendingen) en ${auditN} auditregels die in testmodus of over testdata zijn ontstaan. Records zonder dit kenmerk blijven staan. Test-stamdata die nog door echte gegevens wordt gebruikt, blijft ook staan.`,
      confirmLabel: "Testdata verwijderen", destructive: true,
    });
    if (!ok) return;
    setBusy({ what: "Testdata verwijderen", done: 0, total: 0 });
    const saved = await update(removeTestData, "Testdata verwijderd", { audit: sys("Testdata verwijderd", `${t.suppliers} leveranciers en ${t.shipments} zendingen`, false), progress: progress("Testdata verwijderen"), perm: "adm.master" });
    const pa = await purge(progress("Auditregels van testdata wissen"));
    setBusy(null);
    if (saved && pa.ok) toast.success(`Testdata verwijderd, inclusief ${pa.n} auditregels.${kept ? ` ${kept} stamdatarecord(s) met kenmerk Testdata zijn bewaard omdat echte gegevens ze gebruiken.` : ""}`);
    else toast.error("Niet alle testdata of auditregels konden worden verwijderd. Probeer het opnieuw.");
  };

  const pct = busy && busy.total ? Math.round((busy.done / busy.total) * 100) : 0;
  return (
    <section aria-labelledby="h-test" className="mt-4 rounded-lg border bg-card">
      <div className="flex flex-wrap items-center gap-3 border-b p-4">
        <DatabaseZap className="size-5 text-muted-foreground" aria-hidden="true" />
        <div className="min-w-0 flex-1">
          <h2 id="h-test" className="font-semibold">Testdata voor demonstraties</h2>
          <p className="text-sm text-muted-foreground">Vul Leveranciers &amp; bronnen en Zendingen met een herkenbare voorbeeldset om de app te tonen. Alle testrecords krijgen het kenmerk Testdata. Je kunt de set zo vaak toevoegen als je wilt; verwijderen raakt uitsluitend records met dit kenmerk.</p>
        </div>
        <div className="flex flex-wrap gap-2">
          <Button size="sm" disabled={!may || !!busy} onClick={() => void fill()}><DatabaseZap aria-hidden="true" />Vul systeem met testdata</Button>
          <Button size="sm" variant="outline" disabled={!may || !has || !!busy} onClick={() => void clear()}><Trash2 aria-hidden="true" />Verwijder testdata</Button>
        </div>
      </div>
      <div className={cn("flex flex-wrap items-start gap-3 border-b p-4", markOn && TONE.amber)}>
        <Switch id="mark-test" checked={markOn} disabled={!may || !co || !!busy} onCheckedChange={(v) => void setMark(v)} aria-describedby="mark-test-desc" />
        <div className="min-w-0 flex-1">
          <label htmlFor="mark-test" className="text-sm font-medium">Nieuwe data kenmerken als testdata</label>
          <p id="mark-test-desc" className="text-xs opacity-80">
            {!co ? "Leg eerst de bedrijfsgegevens vast om deze optie te gebruiken." : markOn
              ? "Ingeschakeld: alles wat je nu handmatig aanmaakt bij Leveranciers & bronnen en Zendingen (ook documenten, controles, vrijgaven en nieuwe stamdata) en alle auditregels die nu ontstaan krijgen het kenmerk Testdata en worden verwijderd met Verwijder testdata. Schakel uit voordat je met echte gegevens werkt."
              : "Schakel in tijdens een demonstratie: handmatig aangemaakte leveranciers, bronnen en zendingen krijgen dan het kenmerk Testdata en worden meegenomen bij Verwijder testdata."}
          </p>
        </div>
      </div>
      <div className="space-y-2 p-4 text-sm">
        {busy ? (
          <div role="status" className="space-y-2">
            <p className="flex items-center gap-2"><Loader2 className="size-4 animate-spin" aria-hidden="true" />{busy.what}: {busy.total ? `${busy.done} van ${busy.total} records opgeslagen (${pct}%)` : "voorbereiden…"} Sluit de app niet.</p>
            <div className="h-2 overflow-hidden rounded bg-muted" aria-hidden="true"><div className="h-full bg-primary transition-all" style={{ width: `${pct}%` }} /></div>
          </div>
        ) : has ? (
          <p><Pill tone="blue">Aanwezig</Pill> <span className="ml-1">{t.suppliers} testleveranciers en {t.shipments} testzendingen ({t.records} records en {auditN} auditregels met het kenmerk Testdata).</span></p>
        ) : (
          <p><Pill tone="gray">Niet aanwezig</Pill> <span className="ml-1">Er staat geen testdata in het systeem.</span></p>
        )}
        {!may && <p className="text-xs text-muted-foreground">Vereist het recht “{PERM_LABEL["adm.master"]}”.</p>}
      </div>
    </section>
  );
}
