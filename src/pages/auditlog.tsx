import { Fragment, useMemo, useState } from "react";
import { ChevronDown, ChevronRight, Download, Lock, RefreshCw, Search, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { NativeSelect, NativeSelectOption } from "@/components/ui/native-select";
import { Table, TableBody, TableCaption, TableCell, TableHead, TableHeader, TableRow } from "@/components/ui/table";
import { LiveStatus } from "@/components/live-status";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useMe } from "@/components/user-switcher";
import { useAudit, useRecords } from "@/data/sharepoint";
import { COLL, type AuditEntry } from "@/data/audit";
import { PERM_LABEL, fmt, ucan, type Data } from "@/data/eudr";
import { Pill, TONE, type ToneKey } from "@/pages/home";
import { cn } from "@/lib/utils";

const TYPES = ["Aangemaakt", "Gewijzigd", "Verwijderd", "Aanmelding", "Geweigerd", "Systeem"];
const TYC: Record<string, ToneKey> = { Aangemaakt: "green", Gewijzigd: "amber", Verwijderd: "red", Systeem: "gray", Aanmelding: "blue", Geweigerd: "red" };
const p2 = (n: number) => String(n).padStart(2, "0");
const tsF = (t: string) => { const d = new Date(t); if (isNaN(d.getTime())) return t || "—"; return `${fmt(`${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`)} ${p2(d.getHours())}:${p2(d.getMinutes())}:${p2(d.getSeconds())}`; };
const day = (t: string) => { const d = new Date(t); return isNaN(d.getTime()) ? "" : `${d.getFullYear()}-${p2(d.getMonth() + 1)}-${p2(d.getDate())}`; };

export function AuditlogPage() {
  const rec = useRecords();
  const audit = useAudit();
  if (rec.query.isPending || audit.isPending) return <div id="werkgebied" tabIndex={-1} className="p-6"><LoadingState /></div>;
  if (rec.query.isError || !rec.data || audit.isError || !audit.data) {
    const err = rec.query.error ?? audit.error;
    return (
      <div id="werkgebied" tabIndex={-1} className="p-6">
        <ConnectorErrorState error={err} connector="SharePoint" action={<Button variant="outline" onClick={() => { void rec.query.refetch(); void audit.refetch(); }}>Opnieuw proberen</Button>} />
      </div>
    );
  }
  return <Audit d={rec.data} list={audit.data} fetching={audit.isFetching} refetch={() => void audit.refetch()} />;
}

function Audit({ d, list, fetching, refetch }: { d: Data; list: AuditEntry[]; fetching: boolean; refetch: () => void }) {
  const me = useMe(d);
  const canExport = ucan(d, me, "adm.audit");
  const [q, setQ] = useState("");
  const [user, setUser] = useState("");
  const [coll, setColl] = useState("");
  const [type, setType] = useState("");
  const [from, setFrom] = useState("");
  const [to, setTo] = useState("");
  const [open, setOpen] = useState<Record<number, boolean>>({});
  const [live, setLive] = useState({ n: 0, m: "" });
  const say = (m: string) => setLive((o) => ({ n: o.n + 1, m }));

  const users = useMemo(() => [...new Set(list.map((e) => e.user))].sort(), [list]);
  const ql = q.trim().toLowerCase();
  const rows = useMemo(() => list.filter((e) => (!user || e.user === user) && (!coll || e.coll === coll) && (!type || e.type === type) && (!from || day(e.ts) >= from) && (!to || day(e.ts) <= to) &&
    (!ql || [e.label, e.action, e.rid, e.user, ...e.changes.map((c) => `${c.f} ${c.o} ${c.n}`)].join(" ").toLowerCase().includes(ql))).slice().reverse(), [list, user, coll, type, from, to, ql]);
  const shown = rows.slice(0, 200);
  const filtered = !!(q || user || coll || type || from || to);

  const exportCsv = () => {
    const esc = (x: unknown) => `"${String(x ?? "").replace(/"/g, '""')}"`;
    const lines = [["Volgnr", "Tijdstip", "Gebruiker", "Rol", "Actie", "Soort", "Onderdeel", "Record-ID", "Record", "Veld", "Oud", "Nieuw", "Hash"].join(";")];
    rows.slice().reverse().forEach((e) => (e.changes.length ? e.changes : [{ f: "", o: "", n: "" }]).forEach((c) =>
      lines.push([e.seq, e.ts, e.user, e.role, e.action, e.type, COLL[e.coll] ?? "", e.rid, e.label, c.f, c.o, c.n, e.hash].map(esc).join(";"))));
    const blob = new Blob(["\ufeff" + lines.join("\r\n")], { type: "text/csv;charset=utf-8" });
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = `auditlog_${day(new Date().toISOString())}.csv`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
    say(`${rows.length} auditregels geëxporteerd.`);
  };

  const kpi = (l: string, val: React.ReactNode, tone?: ToneKey) => (
    <div className={cn("flex min-w-44 flex-1 flex-col rounded-lg border bg-card px-3 py-2", tone && TONE[tone])}>
      <span className="text-xs opacity-80">{l}</span><span className="text-lg font-semibold">{val}</span>
    </div>
  );

  return (
    <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-7xl flex-col gap-4 p-4 outline-none lg:p-6">
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div>
          <h1 data-tour="audit" className="text-2xl font-semibold tracking-tight">Auditlog</h1>
          <p className="max-w-3xl text-sm text-muted-foreground">Alle wijzigingen in de applicatie, automatisch vastgelegd met tijdstip, gebruiker en oude en nieuwe waarde. Het auditlog is alleen-lezen en kan in de applicatie niet worden gewijzigd of verwijderd.</p>
        </div>
      </div>

      <div className="flex flex-wrap gap-2">
        {kpi("Auditregels", list.length)}
        {kpi("Eerste registratie", list[0] ? tsF(list[0].ts) : "—")}
        {kpi("Laatste registratie", list.length ? tsF(list[list.length - 1].ts) : "—")}
      </div>

      <section aria-labelledby="h-reg" className="rounded-lg border bg-card">
        <div className="flex flex-wrap items-center gap-2 border-b p-3">
          <h2 id="h-reg" className="font-semibold">Registraties</h2>
          <span className="text-sm text-muted-foreground">{rows.length} van {list.length}{rows.length > 200 ? " · eerste 200 getoond, verfijn het filter" : ""}</span>
          <span className="flex-1" />
          <Button size="sm" variant="outline" onClick={refetch} disabled={fetching}><RefreshCw aria-hidden="true" className={cn(fetching && "animate-spin")} />Vernieuwen</Button>
          <Button size="sm" disabled={!canExport || !rows.length} onClick={exportCsv} aria-describedby={!canExport ? "exp-why" : undefined}><Download aria-hidden="true" />Exporteren (CSV)</Button>
        </div>
        {!canExport && <p id="exp-why" className="px-3 pt-2 text-xs text-muted-foreground">Exporteren vereist het recht “{PERM_LABEL["adm.audit"]}”.</p>}
        {live.n > 0 && <p className={cn("mx-3 mt-3 rounded-md border p-2 text-sm", TONE.green)}>{live.m}</p>}
        <div className="flex flex-wrap items-end gap-3 p-3">
          <div className="relative min-w-60 flex-1">
            <Search className="pointer-events-none absolute left-2.5 top-2.5 size-4 text-muted-foreground" aria-hidden="true" />
            <Input type="search" aria-label="Zoeken in auditlog" placeholder="Zoek in record, actie of waarde…" className="pl-8" value={q} onChange={(e) => setQ(e.target.value)} />
          </div>
          <NativeSelect aria-label="Gebruiker" value={user} onChange={(e) => setUser(e.target.value)}>
            <NativeSelectOption value="">Alle gebruikers</NativeSelectOption>{users.map((u) => <NativeSelectOption key={u} value={u}>{u}</NativeSelectOption>)}
          </NativeSelect>
          <NativeSelect aria-label="Onderdeel" value={coll} onChange={(e) => setColl(e.target.value)}>
            <NativeSelectOption value="">Alle onderdelen</NativeSelectOption>{Object.entries(COLL).map(([k, l]) => <NativeSelectOption key={k} value={k}>{l}</NativeSelectOption>)}
          </NativeSelect>
          <NativeSelect aria-label="Soort" value={type} onChange={(e) => setType(e.target.value)}>
            <NativeSelectOption value="">Alle soorten</NativeSelectOption>{TYPES.map((t) => <NativeSelectOption key={t} value={t}>{t}</NativeSelectOption>)}
          </NativeSelect>
          <div className="grid gap-1"><Label htmlFor="au-from" className="text-xs">Van</Label><Input id="au-from" type="date" value={from} onChange={(e) => setFrom(e.target.value)} /></div>
          <div className="grid gap-1"><Label htmlFor="au-to" className="text-xs">T/m</Label><Input id="au-to" type="date" value={to} onChange={(e) => setTo(e.target.value)} /></div>
          {filtered && <Button size="sm" variant="outline" onClick={() => { setQ(""); setUser(""); setColl(""); setType(""); setFrom(""); setTo(""); }}>Filters wissen<X aria-hidden="true" /></Button>}
        </div>
        <div className="overflow-x-auto px-2 pb-2">
          <Table>
            <TableCaption className="sr-only">Auditregels, nieuwste eerst</TableCaption>
            <TableHeader><TableRow>{["#", "Tijdstip", "Gebruiker", "Actie", "Soort", "Onderdeel", "Record", "Wijzigingen"].map((h) => <TableHead key={h} scope="col">{h}</TableHead>)}</TableRow></TableHeader>
            <TableBody>
              {shown.map((e) => {
                const n = e.changes.length, op = !!open[e.seq];
                return (
                  <Fragment key={e.seq}>
                    <TableRow>
                      <TableCell className="text-muted-foreground">{e.seq}</TableCell>
                      <TableCell className="whitespace-nowrap">{tsF(e.ts)}</TableCell>
                      <TableCell><span className="font-semibold">{e.user}</span><span className="block text-xs text-muted-foreground">{e.role}</span></TableCell>
                      <TableCell>{e.action}{e.test && <> <Pill tone="gray">Testdata</Pill></>}</TableCell>
                      <TableCell><Pill tone={TYC[e.type] ?? "gray"}>{e.type}</Pill></TableCell>
                      <TableCell>{COLL[e.coll] ?? "—"}</TableCell>
                      <TableHead scope="row" className="font-semibold">{e.label || "—"}{e.rid && <span className="block text-xs font-normal text-muted-foreground">{e.rid}</span>}</TableHead>
                      <TableCell>
                        {n ? (
                          <Button size="xs" variant="ghost" aria-expanded={op} aria-controls={`au-ch-${e.seq}`} onClick={() => setOpen((o) => ({ ...o, [e.seq]: !op }))}>
                            {op ? <ChevronDown aria-hidden="true" /> : <ChevronRight aria-hidden="true" />}{n} {n === 1 ? "veld" : "velden"}<span className="sr-only"> van regel {e.seq}</span>
                          </Button>
                        ) : <span className="text-muted-foreground">—</span>}
                      </TableCell>
                    </TableRow>
                    {op && n > 0 && (
                      <TableRow id={`au-ch-${e.seq}`} className="bg-muted/40 hover:bg-muted/40">
                        <TableCell colSpan={8}>
                          <table className="w-full max-w-3xl text-sm">
                            <caption className="sr-only">Gewijzigde velden van regel {e.seq}</caption>
                            <thead><tr className="text-left text-xs text-muted-foreground"><th scope="col" className="py-1 pr-4 font-medium">Veld</th><th scope="col" className="py-1 pr-4 font-medium">Oud</th><th scope="col" className="py-1 font-medium">Nieuw</th></tr></thead>
                            <tbody>{e.changes.map((c, i) => (
                              <tr key={i} className="border-t align-top">
                                <th scope="row" className="py-1 pr-4 text-left font-medium">{c.f}</th>
                                <td className="py-1 pr-4 text-red-800 line-through decoration-red-400 dark:text-red-300">{c.o || "—"}</td>
                                <td className="py-1 text-emerald-800 dark:text-emerald-300">{c.n}</td>
                              </tr>
                            ))}</tbody>
                          </table>
                        </TableCell>
                      </TableRow>
                    )}
                  </Fragment>
                );
              })}
              {!shown.length && <TableRow><TableCell colSpan={8} className="py-8 text-center text-muted-foreground">{list.length ? "Geen registraties voor dit filter." : "Nog geen registraties. De eerste wijziging in de applicatie start het auditlog."}</TableCell></TableRow>}
            </TableBody>
          </Table>
        </div>
        <p className="flex items-start gap-2 border-t p-3 text-xs text-muted-foreground"><Lock className="mt-0.5 size-3.5 shrink-0" aria-hidden="true" />
          Er zijn bewust geen knoppen om auditregels te wijzigen of te verwijderen.</p>
      </section>
      <LiveStatus>{live.n ? `${live.m} (${live.n})` : ""}</LiveStatus>
    </div>
  );
}
