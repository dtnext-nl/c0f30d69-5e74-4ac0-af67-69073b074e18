import { useRef, useState } from "react";
import { AlertTriangle, Check, Minus, Pencil, Plus, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Label } from "@/components/ui/label";
import { NativeSelect, NativeSelectOption } from "@/components/ui/native-select";
import { Table, TableBody, TableCaption, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { LiveStatus } from "@/components/live-status";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useMe } from "@/components/user-switcher";
import { useConfirm } from "@/hooks/use-confirm";
import { useRecords, type SaveState } from "@/data/sharepoint";
import { cn } from "@/lib/utils";
import {
  ALL_PERMS, PERM_GROUPS, PERM_LABEL, SECMSG, nid, secOk, ucan, uroleUsed, userUsed, valURole, valUser,
  type Data, type Perm, type URole, type User,
} from "@/data/eudr";
import { FormDialog, Pill, TONE, type FormSpec } from "@/pages/home";
import { ADMIN_NAME, ADMIN_ROLE, adminBreak } from "@/data/access";

type TabKey = "users" | "uroles" | "rights";
const Active = ({ v }: { v: boolean }) => <Pill tone={v ? "green" : "gray"}>{v ? "Actief" : "Inactief"}</Pill>;
const sortP = (ps: Perm[]) => ALL_PERMS.filter((p) => ps.includes(p));
const sameP = (a: Perm[], b: Perm[]) => sortP(a).join() === sortP(b).join();

export function BeveiligingPage() {
  const { query, data, state, update } = useRecords();
  if (query.isPending) return <div id="werkgebied" tabIndex={-1} className="p-6"><LoadingState /></div>;
  if (query.isError || !data) {
    return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <ConnectorErrorState error={query.error} connector="SharePoint" action={<Button variant="outline" onClick={() => void query.refetch()}>Opnieuw proberen</Button>} />
      </div>
    );
  }
  return <Security d={data} state={state} update={update} />;
}

function Security({ d, state, update }: { d: Data; state: SaveState; update: (fn: (x: Data) => Data, action?: string) => Promise<boolean> }) {
  const confirm = useConfirm();
  const me = useMe(d);
  const [tab, setTab] = useState<TabKey>("users");
  const [form, setForm] = useState<FormSpec | null>(null);
  const [notice, setNotice] = useState<{ t: TabKey; msg: string } | null>(null);
  const [live, setLive] = useState({ n: 0, m: "" });
  const [roleSel, setRoleSel] = useState("");
  const [userSel, setUserSel] = useState("");
  const [drafts, setDrafts] = useState<Record<string, Perm[]>>({});
  const [copyFrom, setCopyFrom] = useState("");
  const headRef = useRef<HTMLHeadingElement>(null);

  const maySec = ucan(d, me, "adm.security");
  const mayRights = ucan(d, me, "adm.rights");
  const myRole = d.uroles.find((r) => r.id === me.role);
  const roleName = (id: string) => d.uroles.find((r) => r.id === id)?.name ?? "—";
  const commit = (msg: string, fn: (x: Data) => Data) => { void update(fn, msg).then((ok) => { if (ok) setLive((o) => ({ n: o.n + 1, m: msg })); }); };

  /* ---------- users ---------- */
  const userForm = (u: User | null) => {
    if (!maySec) return;
    setNotice(null);
    const roleOpts: [string, string][] = [["", "— kies rol —"], ...d.uroles.filter((r) => r.active || r.id === u?.role).map((r) => [r.id, r.name + (r.active ? "" : " (inactief)")] as [string, string])];
    setForm({
      title: u ? "Wijzigen · Gebruiker" : "Nieuw · Gebruiker",
      fields: [
        { k: "name", l: "Naam", req: true }, { k: "email", l: "E-mail", type: "email", req: true },
        { k: "role", l: "Gebruikersrol", type: "select", req: true, opts: roleOpts }, { k: "active", l: "Actief", type: "chk" },
      ],
      init: u ? { name: u.name, email: u.email, role: u.role, active: u.active ? "1" : "" } : { role: "", active: "1" },
      validate: (v) => {
        const e = valUser(d, v, u?.id ?? null);
        if (e) return e;
        const rec: User = { id: u?.id ?? "NEW", name: v.name, email: v.email, role: v.role, active: v.active === "1" };
        return adminBreak(d, { uroles: d.uroles, users: u ? d.users.map((x) => (x.id === u.id ? rec : x)) : [...d.users, rec] }) || undefined;
      },
      save: (v) => {
        const rec: User = { id: u?.id ?? nid("USR-", d.users), name: v.name, email: v.email, role: v.role, active: v.active === "1" };
        commit(u ? `Gebruiker ${rec.name} opgeslagen.` : `Gebruiker ${rec.name} toegevoegd.`, (x) => ({ ...x, users: u ? x.users.map((y) => (y.id === u.id ? rec : y)) : [...x.users, rec] }));
      },
    });
  };
  const removeUser = async (u: User) => {
    if (!maySec) return;
    const why = userUsed(d, u.id, me.id) || adminBreak(d, { uroles: d.uroles, users: d.users.filter((x) => x.id !== u.id) }).replace(/^Niet toegestaan: /, "");
    if (why) { setNotice({ t: "users", msg: `${u.name} kan niet worden verwijderd: ${why} Deactiveer de gebruiker in plaats daarvan.` }); return; }
    if (!(await confirm({ title: `${u.name} verwijderen?`, description: "De gebruiker wordt definitief verwijderd.", confirmLabel: "Verwijderen", destructive: true }))) return;
    setNotice(null);
    headRef.current?.focus();
    commit(`Gebruiker ${u.name} verwijderd.`, (x) => ({ ...x, users: x.users.filter((y) => y.id !== u.id) }));
  };

  /* ---------- roles ---------- */
  const roleForm = (r: URole | null) => {
    if (!maySec) return;
    setNotice(null);
    setForm({
      title: r ? "Wijzigen · Gebruikersrol" : "Nieuw · Gebruikersrol",
      fields: [{ k: "name", l: "Rolnaam", req: true }, { k: "active", l: "Actief", type: "chk" }, { k: "desc", l: "Omschrijving", full: true, hint: "Maximaal 200 tekens." }],
      init: r ? { name: r.name, desc: r.desc, active: r.active ? "1" : "" } : { active: "1" },
      validate: (v) => {
        const e = valURole(d, v, r?.id ?? null);
        if (e || !r) return e;
        return adminBreak(d, { users: d.users, uroles: d.uroles.map((x) => (x.id === r.id ? { ...x, name: v.name, desc: v.desc ?? "", active: v.active === "1" } : x)) }) || undefined;
      },
      save: (v) => {
        const rec: URole = { id: r?.id ?? nid("URL-", d.uroles), name: v.name, desc: v.desc ?? "", perms: r?.perms ?? [], active: v.active === "1" };
        commit(r ? `Rol ${rec.name} opgeslagen.` : `Rol ${rec.name} aangemaakt. Kies nu de functies.`, (x) => ({ ...x, uroles: r ? x.uroles.map((y) => (y.id === r.id ? rec : y)) : [...x.uroles, rec] }));
        if (!r) { setRoleSel(rec.id); setUserSel(""); setTab("rights"); }
      },
    });
  };
  const removeRole = async (r: URole) => {
    if (!maySec) return;
    const why = r.id === ADMIN_ROLE ? `De rol ${ADMIN_NAME} is beschermd en kan niet worden verwijderd.` : uroleUsed(d, r.id);
    if (why) { setNotice({ t: "uroles", msg: `${r.name} kan niet worden verwijderd. ${why}` }); return; }
    if (!(await confirm({ title: `Rol ${r.name} verwijderen?`, description: "De rol en de toegewezen functies worden definitief verwijderd.", confirmLabel: "Verwijderen", destructive: true }))) return;
    setNotice(null);
    headRef.current?.focus();
    commit(`Rol ${r.name} verwijderd.`, (x) => ({ ...x, uroles: x.uroles.filter((y) => y.id !== r.id) }));
  };

  /* ---------- functies per rol ---------- */
  const role = d.uroles.find((r) => r.id === roleSel) ?? d.uroles[0];
  const draftOf = (r: URole) => drafts[r.id] ?? r.perms;
  const dirty = (r: URole) => !!drafts[r.id] && !sameP(drafts[r.id], r.perms);
  const locked = role?.id === ADMIN_ROLE;
  const setDraft = (ps: Perm[]) => { if (role && mayRights && !locked) setDrafts((o) => ({ ...o, [role.id]: sortP(ps) })); };
  const saveRights = () => {
    if (!role || !mayRights || !dirty(role)) return;
    const np = draftOf(role);
    const after = d.uroles.map((x) => (x.id === role.id ? { ...x, perms: np } : x));
    if (!secOk(after, d.users)) { setNotice({ t: "rights", msg: SECMSG }); return; }
    const ab = adminBreak(d, { users: d.users, uroles: after });
    if (ab) { setNotice({ t: "rights", msg: ab }); return; }
    const add = np.filter((p) => !role.perms.includes(p)).length, rem = role.perms.filter((p) => !np.includes(p)).length;
    setNotice(null);
    setDrafts((o) => { const n = { ...o }; delete n[role.id]; return n; });
    commit(`${role.name} opgeslagen: ${add} toegekend, ${rem} ingetrokken.`, (x) => ({ ...x, uroles: x.uroles.map((y) => (y.id === role.id ? { ...y, perms: np } : y)) }));
  };

  const tabs: [TabKey, string, number][] = [["users", "Gebruikers", d.users.length], ["uroles", "Gebruikersrollen", d.uroles.length], ["rights", "Functies per rol", d.uroles.length]];
  const warn = (msg: string) => <p className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", TONE.amber)}><AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" /><span>{msg}</span></p>;
  const alert = (t: TabKey) => notice?.t === t && (
    <p role="alert" className={cn("flex items-start gap-2 rounded-md border p-2 text-sm", TONE.amber)}><AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" />{notice.msg}</p>
  );

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-6xl flex-col gap-4 p-4 outline-none lg:p-6">
      {state === "failed" && <p role="alert" className={cn("rounded-md border p-2 text-sm", TONE.red)}>Je laatste wijziging kon niet volledig in SharePoint worden opgeslagen. De gegevens zijn opnieuw geladen; controleer de wijziging en probeer het opnieuw.</p>}
      {state === "saving" && <p className="text-xs text-muted-foreground" aria-hidden="true">Wijzigingen opslaan…</p>}

      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <p className="text-xs text-muted-foreground">Beveiliging</p>
          <h1 data-tour="sec" ref={headRef} tabIndex={-1} className="text-2xl font-semibold tracking-tight outline-none">Gebruikers, rollen en rechten</h1>
          <p className="text-sm text-muted-foreground">Iedere gebruiker heeft één rol; de rol bepaalt welke functies iemand mag uitvoeren. Iedere rol ziet alle schermen.</p>
        </div>
      </div>

      <Tabs value={tab} onValueChange={(v) => { setTab(v as TabKey); setNotice(null); }}>
        <TabsList className="flex-wrap">
          {tabs.map(([k, l, n]) => <TabsTrigger key={k} value={k}>{l}{k !== "rights" && <span className="text-muted-foreground"> ({n})</span>}</TabsTrigger>)}
        </TabsList>

        {/* ---------------- users ---------------- */}
        <TabsContent value="users" className="flex flex-col gap-3">
          {!maySec && warn(`Je rol ${myRole?.name ?? "—"} heeft niet het recht “${PERM_LABEL["adm.security"]}”. Je kunt gebruikers alleen inzien.`)}
          {alert("users")}
          <section aria-labelledby="h-users" className="rounded-lg border bg-card">
            <div className="flex flex-wrap items-center gap-3 border-b p-4">
              <div className="min-w-0 flex-1">
                <h2 id="h-users" className="font-semibold">Gebruikers <span className="text-sm font-normal text-muted-foreground">· {d.users.length} records</span></h2>
                <p className="text-sm text-muted-foreground">Gebruikers van de applicatie. Iedere gebruiker heeft één gebruikersrol.</p>
              </div>
              <Button size="sm" disabled={!maySec} onClick={() => userForm(null)}><Plus aria-hidden="true" />Nieuwe gebruiker</Button>
            </div>
            <div className="overflow-x-auto p-2">
              <Table>
                <TableCaption className="sr-only">Gebruikers</TableCaption>
                <TableHeader><TableRow><TableHead scope="col">Gebruiker</TableHead><TableHead scope="col">E-mail</TableHead><TableHead scope="col">Gebruikersrol</TableHead><TableHead scope="col">Functies</TableHead><TableHead scope="col">Status</TableHead><TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
                <TableBody>
                  {d.users.map((u) => {
                    const n = ALL_PERMS.filter((p) => ucan(d, u, p)).length;
                    return (
                      <TableRow key={u.id}>
                        <TableHead scope="row" className="font-medium">{u.name}{u.id === me.id && <span className="ml-2 rounded border px-1.5 py-0.5 text-xs font-normal">jij</span>}</TableHead>
                        <TableCell>{u.email}</TableCell>
                        <TableCell>{roleName(u.role)}</TableCell>
                        <TableCell>
                          <Button variant="link" size="sm" className="h-auto p-0" onClick={() => { setRoleSel(u.role); setUserSel(u.id); setTab("rights"); }}>
                            {n ? `${n} / ${ALL_PERMS.length}` : "Alleen inzien"} · bekijken<span className="sr-only"> voor {u.name}</span>
                          </Button>
                        </TableCell>
                        <TableCell><Active v={u.active} /></TableCell>
                        <TableCell>
                          <div className="flex justify-end gap-1">
                            <Button size="icon-sm" variant="ghost" disabled={!maySec} aria-label={`${u.name} wijzigen`} onClick={() => userForm(u)}><Pencil aria-hidden="true" /></Button>
                            <Button size="icon-sm" variant="ghost" disabled={!maySec} aria-label={`${u.name} verwijderen`} onClick={() => void removeUser(u)}><Trash2 aria-hidden="true" /></Button>
                          </div>
                        </TableCell>
                      </TableRow>
                    );
                  })}
                  {!d.users.length && <TableRow><TableCell colSpan={6} className="py-6 text-center text-muted-foreground">Nog geen gebruikers.</TableCell></TableRow>}
                </TableBody>
              </Table>
            </div>
          </section>
        </TabsContent>

        {/* ---------------- roles ---------------- */}
        <TabsContent value="uroles" className="flex flex-col gap-3">
          {!maySec && warn(`Je rol ${myRole?.name ?? "—"} heeft niet het recht “${PERM_LABEL["adm.security"]}”. Je kunt rollen alleen inzien.`)}
          {alert("uroles")}
          <section aria-labelledby="h-uroles" className="rounded-lg border bg-card">
            <div className="flex flex-wrap items-center gap-3 border-b p-4">
              <div className="min-w-0 flex-1">
                <h2 id="h-uroles" className="font-semibold">Gebruikersrollen <span className="text-sm font-normal text-muted-foreground">· {d.uroles.length} records</span></h2>
                <p className="text-sm text-muted-foreground">Welke functies een rol mag uitvoeren stel je in op het tabblad Functies per rol.</p>
              </div>
              <Button size="sm" disabled={!maySec} onClick={() => roleForm(null)}><Plus aria-hidden="true" />Nieuwe rol</Button>
            </div>
            <div className="overflow-x-auto p-2">
              <Table>
                <TableCaption className="sr-only">Gebruikersrollen</TableCaption>
                <TableHeader><TableRow><TableHead scope="col">Rol</TableHead><TableHead scope="col">Functies</TableHead><TableHead scope="col">Gebruikers</TableHead><TableHead scope="col">Status</TableHead><TableHead scope="col"><span className="sr-only">Acties</span></TableHead></TableRow></TableHeader>
                <TableBody>
                  {d.uroles.map((r) => (
                    <TableRow key={r.id}>
                      <TableHead scope="row" className="font-medium">{r.name}{r.id === ADMIN_ROLE && <span className="ml-2"><Pill tone="blue">beschermd</Pill></span>}{r.desc && <span className="block text-xs font-normal text-muted-foreground">{r.desc}</span>}</TableHead>
                      <TableCell>
                        <Button variant="link" size="sm" className="h-auto p-0" onClick={() => { setRoleSel(r.id); setUserSel(""); setTab("rights"); }}>
                          {r.perms.length} / {ALL_PERMS.length} · instellen<span className="sr-only"> voor {r.name}</span>
                        </Button>
                      </TableCell>
                      <TableCell>{d.users.filter((u) => u.role === r.id).length}</TableCell>
                      <TableCell><Active v={r.active} /></TableCell>
                      <TableCell>
                        <div className="flex justify-end gap-1">
                          <Button size="icon-sm" variant="ghost" disabled={!maySec} aria-label={`${r.name} wijzigen`} onClick={() => roleForm(r)}><Pencil aria-hidden="true" /></Button>
                          <Button size="icon-sm" variant="ghost" disabled={!maySec || r.id === ADMIN_ROLE} aria-label={`${r.name} verwijderen`} onClick={() => void removeRole(r)}><Trash2 aria-hidden="true" /></Button>
                        </div>
                      </TableCell>
                    </TableRow>
                  ))}
                  {!d.uroles.length && <TableRow><TableCell colSpan={5} className="py-6 text-center text-muted-foreground">Nog geen rollen.</TableCell></TableRow>}
                </TableBody>
              </Table>
            </div>
          </section>
        </TabsContent>

        {/* ---------------- functies per rol ---------------- */}
        <TabsContent value="rights" className="flex flex-col gap-3">
          {!mayRights && warn(`Je rol ${myRole?.name ?? "—"} heeft niet het recht “${PERM_LABEL["adm.rights"]}”. Je kunt de instellingen alleen inzien.`)}
          {alert("rights")}
          {!role ? <p className="rounded-lg border bg-card p-6 text-center text-muted-foreground">Er zijn nog geen gebruikersrollen. Maak eerst een rol aan.</p> : (
            <div className="grid gap-4 lg:grid-cols-[280px_minmax(0,1fr)]">
              <div className="flex flex-col gap-4">
                <section aria-labelledby="h-zoek" className="rounded-lg border bg-card p-4">
                  <h2 id="h-zoek" className="mb-2 font-semibold">Zoek via gebruiker</h2>
                  <Label htmlFor="rr-user" className="mb-1">Gebruiker</Label>
                  <NativeSelect id="rr-user" className="w-full" value={userSel} onChange={(e) => { const u = d.users.find((x) => x.id === e.target.value); setUserSel(e.target.value); if (u) setRoleSel(u.role); }}>
                    <NativeSelectOption value="">— kies een gebruiker —</NativeSelectOption>
                    {d.users.map((u) => <NativeSelectOption key={u.id} value={u.id}>{u.name} · {roleName(u.role)}</NativeSelectOption>)}
                  </NativeSelect>
                  <p className="mt-2 text-xs text-muted-foreground">
                    {userSel && d.users.find((u) => u.id === userSel) ? <>{d.users.find((u) => u.id === userSel)!.name} heeft de rol <b>{roleName(d.users.find((u) => u.id === userSel)!.role)}</b>. Die rol is geopend.</> : "Een gebruiker heeft één rol. Kies je een gebruiker, dan opent zijn rol."}
                  </p>
                </section>
                <nav aria-labelledby="h-rollen" className="rounded-lg border bg-card p-2">
                  <h2 id="h-rollen" className="px-2 pb-1 pt-2 font-semibold">Gebruikersrollen</h2>
                  <ul className="flex flex-col gap-1">
                    {d.uroles.map((r) => {
                      const n = d.users.filter((u) => u.role === r.id).length;
                      return (
                        <li key={r.id}>
                          <button type="button" aria-current={r.id === role.id ? "true" : undefined}
                            onClick={() => { setRoleSel(r.id); const u = d.users.find((x) => x.id === userSel); if (u && u.role !== r.id) setUserSel(""); setNotice(null); }}
                            className={cn("flex w-full items-center gap-3 rounded-md px-2 py-2 text-left text-sm hover:bg-muted focus-visible:outline-2 focus-visible:outline-ring", r.id === role.id && "bg-muted ring-1 ring-primary/40")}>
                            <span className="grid size-7 shrink-0 place-items-center rounded-full bg-primary/10 text-xs font-semibold">{draftOf(r).length}</span>
                            <span className="min-w-0 flex-1"><span className="block font-medium">{r.name}</span><span className="block text-xs text-muted-foreground">{n} gebruiker{n === 1 ? "" : "s"}{r.active ? "" : " · inactief"}</span></span>
                            {dirty(r) && <Pill tone="amber">gewijzigd</Pill>}
                          </button>
                        </li>
                      );
                    })}
                  </ul>
                </nav>
              </div>

              <section aria-labelledby="h-role" className="rounded-lg border bg-card p-4">
                <div className="mb-3 flex flex-wrap items-start gap-3">
                  <div className="min-w-0 flex-1">
                    <h2 id="h-role" className="text-lg font-semibold">{role.name}</h2>
                    {role.desc && <p className="text-sm text-muted-foreground">{role.desc}</p>}
                  </div>
                  <span className="rounded border px-2 py-0.5 text-xs">{draftOf(role).length} / {ALL_PERMS.length} functies</span>
                </div>
                <p className={cn("mb-3 rounded-md border p-2 text-sm", TONE.blue)}>
                  Geldt voor {(() => { const us = d.users.filter((u) => u.role === role.id); return us.length ? <>{us.length} gebruiker{us.length === 1 ? "" : "s"}: <b>{us.map((u) => u.name).join(", ")}</b></> : "nog geen gebruikers"; })()}.
                </p>
                {locked && <p className={cn("mb-3 rounded-md border p-2 text-sm", TONE.blue)}>De rol {ADMIN_NAME} houdt altijd alle rechten. Beheerdersrechten kunnen niet worden ingetrokken.</p>}
                {mayRights && !locked && (
                  <div className="mb-3 flex flex-wrap items-center gap-2">
                    <Button size="sm" variant="outline" onClick={() => setDraft([...ALL_PERMS])}>Alles aan</Button>
                    <Button size="sm" variant="outline" onClick={() => setDraft([])}>Alles uit</Button>
                    {d.uroles.length > 1 && (
                      <>
                        <NativeSelect size="sm" aria-label="Kopieer functies van rol" value={copyFrom} onChange={(e) => setCopyFrom(e.target.value)}>
                          <NativeSelectOption value="">Kopieer functies van…</NativeSelectOption>
                          {d.uroles.filter((r) => r.id !== role.id).map((r) => <NativeSelectOption key={r.id} value={r.id}>{r.name}</NativeSelectOption>)}
                        </NativeSelect>
                        <Button size="sm" variant="outline" disabled={!copyFrom} onClick={() => { const src = d.uroles.find((r) => r.id === copyFrom); if (src) { setDraft([...src.perms]); setCopyFrom(""); } }}>Kopiëren</Button>
                      </>
                    )}
                  </div>
                )}
                <div className="grid gap-3 md:grid-cols-2">
                  {PERM_GROUPS.map(([g, ps]) => {
                    const cur = draftOf(role);
                    const on = ps.filter(([p]) => cur.includes(p)).length;
                    return (
                      <fieldset key={g} className="rounded-md border p-3">
                        <legend className="flex w-full items-center gap-2 px-1 text-sm font-semibold">
                          {g} <span className="font-normal text-muted-foreground">{on} / {ps.length}</span>
                        </legend>
                        {mayRights && !locked && (
                          <Button size="xs" variant="link" className="mb-1 h-auto p-0" onClick={() => { const ks = ps.map(([p]) => p); setDraft(on === ps.length ? cur.filter((p) => !ks.includes(p)) : [...cur, ...ks.filter((k) => !cur.includes(k))]); }}>
                            {on === ps.length ? "Alles uit" : "Alles aan"}<span className="sr-only"> voor {g}</span>
                          </Button>
                        )}
                        <div className="flex flex-col gap-1.5">
                          {ps.map(([p, l]) => {
                            const chk = cur.includes(p), was = role.perms.includes(p);
                            return (
                              <label key={p} className={cn("flex items-start gap-2 rounded px-1 py-0.5 text-sm", chk !== was && "bg-amber-50 dark:bg-amber-950")}>
                                <input type="checkbox" className="mt-0.5 size-4 accent-[var(--primary)]" checked={chk} disabled={!mayRights || locked}
                                  onChange={() => setDraft(chk ? cur.filter((x) => x !== p) : [...cur, p])} />
                                <span className="flex-1">{l}</span>
                                {chk !== was && <span className="text-xs text-amber-900 dark:text-amber-200">{chk ? "+ toegevoegd" : "− ingetrokken"}</span>}
                              </label>
                            );
                          })}
                        </div>
                      </fieldset>
                    );
                  })}
                </div>
                {mayRights && !locked && (
                  <div className={cn("mt-4 flex flex-wrap items-center gap-2 rounded-md border p-2 text-sm", dirty(role) && TONE.amber)}>
                    <span className="flex-1">{dirty(role) ? <><b>Niet opgeslagen wijzigingen</b> voor {role.name}</> : "Geen wijzigingen"}</span>
                    <Button size="sm" variant="outline" disabled={!dirty(role)} onClick={() => setDrafts((o) => { const n = { ...o }; delete n[role.id]; return n; })}>Ongedaan maken</Button>
                    <Button size="sm" disabled={!dirty(role)} onClick={saveRights}>Opslaan</Button>
                  </div>
                )}
              </section>
            </div>
          )}

          {!!d.uroles.length && (
            <section aria-labelledby="h-overzicht" className="rounded-lg border bg-card">
              <div className="border-b p-4">
                <h2 id="h-overzicht" className="font-semibold">Overzicht alle rollen</h2>
                <p className="text-sm text-muted-foreground">Opgeslagen situatie, alleen inzien. Kies een rol om te wijzigen.</p>
              </div>
              <div className="overflow-x-auto p-2">
                <Table>
                  <TableCaption className="sr-only">Functies per rol, opgeslagen situatie</TableCaption>
                  <TableHeader>
                    <TableRow>
                      <TableHead scope="col">Functie</TableHead>
                      {d.uroles.map((r) => (
                        <TableHead key={r.id} scope="col" className="text-center">
                          <Button variant="link" size="sm" className="h-auto p-0" onClick={() => { setRoleSel(r.id); setUserSel(""); }}>{r.name}</Button>
                          {!r.active && <span className="block text-xs font-normal text-muted-foreground">inactief</span>}
                        </TableHead>
                      ))}
                    </TableRow>
                  </TableHeader>
                  <TableBody>
                    {PERM_GROUPS.map(([g, ps]) => [
                      <TableRow key={g} className="bg-muted/50"><TableHead scope="colgroup" colSpan={d.uroles.length + 1} className="text-xs uppercase tracking-wide">{g}</TableHead></TableRow>,
                      ...ps.map(([p, l]) => (
                        <TableRow key={p}>
                          <TableHead scope="row" className="font-normal">{l}</TableHead>
                          {d.uroles.map((r) => (
                            <TableCell key={r.id} className="text-center">
                              {r.perms.includes(p)
                                ? <><Check className="mx-auto size-4 text-emerald-700 dark:text-emerald-400" aria-hidden="true" /><span className="sr-only">Toegestaan</span></>
                                : <><Minus className="mx-auto size-4 text-muted-foreground" aria-hidden="true" /><span className="sr-only">Niet toegestaan</span></>}
                            </TableCell>
                          ))}
                        </TableRow>
                      )),
                    ])}
                    <TableRow>
                      <TableHead scope="row">Actieve gebruikers met deze rol</TableHead>
                      {d.uroles.map((r) => <TableCell key={r.id} className="text-center">{d.users.filter((u) => u.role === r.id && u.active).length}</TableCell>)}
                    </TableRow>
                  </TableBody>
                </Table>
              </div>
            </section>
          )}
        </TabsContent>
      </Tabs>

      <FormDialog spec={form} onClose={() => setForm(null)} />
      <LiveStatus>{live.n ? `${live.m} Wijziging ${live.n} opgeslagen.` : ""}</LiveStatus>
    </div>
  );
}
