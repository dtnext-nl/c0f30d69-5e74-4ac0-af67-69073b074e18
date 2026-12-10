import { useEffect, useRef, useState, type ReactNode } from "react";
import { CheckCircle2, Circle, Loader2, ShieldAlert, ShieldCheck, XCircle } from "lucide-react";
import { Button } from "@/components/ui/button";
import { ConnectorErrorState, LoadingState } from "@/components/states";
import { useIdentity, type Identity } from "@/data/identity";
import { useAppendAudit, useLogSession, useRecords } from "@/data/sharepoint";
import { ADMIN_NAME, ADMIN_ROLE, DENY, accessOf, initialized, usersOf, type Access } from "@/data/access";
import { diffData, type AuditDraft } from "@/data/audit";
import { ALL_PERMS, COMPANY_ID, nid, type Data } from "@/data/eudr";

/** Access of the signed-in identity, derived from the SharePoint user registration. */
export function useAccess(): { st: "loading" | "error"; error?: unknown; retry: () => void } | { st: "ready"; access: Access; idn: Identity; d: Data } {
  const idq = useIdentity();
  const { query, data } = useRecords();
  if (idq.isError) return { st: "error", error: idq.error, retry: () => void idq.refetch() };
  if (query.isError) return { st: "error", error: query.error, retry: () => void query.refetch() };
  if (!idq.data || !data) return { st: "loading", retry: () => {} };
  return { st: "ready", access: accessOf(data.uroles, data.users, idq.data), idn: idq.data, d: data };
}

const Frame = ({ children }: { children: ReactNode }) => (
  <div id="werkgebied" tabIndex={-1} className="mx-auto flex w-full max-w-2xl flex-col gap-4 p-6 outline-none">{children}</div>
);

/** Only lets a registered, active user with a valid role into the app; runs the first installation when needed. */
export function AccessGate({ children }: { children: ReactNode }) {
  const a = useAccess();
  const logSession = useLogSession();
  const key = a.st === "ready" ? `${a.access.k}:${a.idn.email}` : "";
  useEffect(() => {
    if (a.st !== "ready") return;
    const k = a.access.k;
    if (k === "ok") logSession(a.d, true, a.access.user.name, a.access.user.id);
    else if (k === "unknown" || k === "dup" || k === "inactive" || k === "norole") logSession(a.d, false, `${a.idn.name} (${a.idn.email}): ${DENY[k]}`, "user" in a.access ? a.access.user.id : "");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [key]);

  if (a.st === "loading") return <Frame><p className="text-sm text-muted-foreground" role="status">Aanmelden en rechten ophalen…</p><LoadingState /></Frame>;
  if (a.st !== "ready") {
    return (
      <Frame>
        <h1 className="text-xl font-semibold">Aanmelden niet gelukt</h1>
        <ConnectorErrorState error={a.error} connector="Microsoft 365" action={<Button variant="outline" onClick={a.retry}>Opnieuw proberen</Button>} />
      </Frame>
    );
  }
  const { access, idn, d } = a;
  if (access.k === "ok") return <>{children}</>;
  if (access.k === "uninit") return <Setup d={d} idn={idn} />;
  if (access.k === "repair") return <Repair d={d} />;
  return (
    <Frame>
      <div className="flex items-start gap-3 rounded-lg border bg-card p-5">
        <ShieldAlert className="mt-0.5 size-6 shrink-0 text-red-700 dark:text-red-400" aria-hidden="true" />
        <div className="grid gap-2">
          <h1 className="text-xl font-semibold">Geen toegang</h1>
          <p>{DENY[access.k]}</p>
          <p className="text-sm text-muted-foreground">Aangemeld als <b>{idn.name}</b> ({idn.email}).</p>
          <p className="text-sm">Vraag de applicatiebeheerder om je als actieve gebruiker met één gebruikersrol te registreren. Deze aanmelding is in de auditlog vastgelegd.</p>
        </div>
      </div>
    </Frame>
  );
}

/** Restores the protected administrator role (e.g. after the app gained new rights). */
function Repair({ d }: { d: Data }) {
  const { update } = useRecords();
  const [failed, setFailed] = useState(false);
  const ran = useRef(false);
  useEffect(() => {
    if (ran.current) return;
    ran.current = true;
    void update((x) => ({ ...x, uroles: x.uroles.map((r) => (r.id === ADMIN_ROLE ? { ...r, active: true, perms: [...ALL_PERMS] } : r)) }), "Beheerdersrol hersteld", { repair: true }).then((ok) => setFailed(!ok));
  }, [update, d]);
  return (
    <Frame>
      {failed
        ? <p role="alert" className="rounded-md border p-3 text-sm">De rol {ADMIN_NAME} kon niet worden hersteld. Probeer het later opnieuw.</p>
        : <p role="status" className="text-sm text-muted-foreground">De rol {ADMIN_NAME} wordt aangevuld met alle rechten…</p>}
    </Frame>
  );
}

/** Builds the minimal base data plus the installer as System Administrator. */
export function initData(x: Data, idn: Identity): { next: Data; uid: string; oldRole: string } {
  const next = structuredClone(x);
  if (!next.company.length) next.company = [{ id: COMPANY_ID, name: "Eigen bedrijf", address: "", postal: "", city: "", country: "", reg: "", vat: "", eori: "", contact: idn.name, email: idn.email, phone: "", web: "", markTest: false }];
  const r = next.uroles.find((y) => y.id === ADMIN_ROLE);
  if (r) { r.active = true; r.perms = [...ALL_PERMS]; }
  else next.uroles.push({ id: ADMIN_ROLE, name: next.uroles.some((y) => y.name.toLowerCase() === ADMIN_NAME.toLowerCase()) ? `${ADMIN_NAME} (systeem)` : ADMIN_NAME, desc: "Beschermde beheerdersrol met alle rechten. Er blijft altijd minimaal één actieve beheerder.", perms: [...ALL_PERMS], active: true });
  const mine = usersOf(next.users, idn);
  let uid: string, oldRole = "";
  if (mine.length) {
    const u = mine[0];
    uid = u.id; oldRole = next.uroles.find((y) => y.id === u.role)?.name ?? "";
    u.role = ADMIN_ROLE; u.active = true;
    next.users = next.users.filter((y) => y === u || !mine.includes(y));
  } else {
    uid = nid("USR-", next.users);
    const name = next.users.some((y) => y.name.toLowerCase() === idn.name.toLowerCase()) ? `${idn.name} (${idn.email})` : idn.name;
    next.users.push({ id: uid, name: name.slice(0, 80), email: idn.email, role: ADMIN_ROLE, active: true });
  }
  return { next, uid, oldRole };
}

type StepSt = "todo" | "busy" | "ok" | "fail";
const STEPS = ["Aanmelding bevestigen", "Basisgegevens controleren en aanvullen", "Installateur registreren als gebruiker", `Rol ${ADMIN_NAME} met alle rechten toekennen`, "Beheerderstoegang controleren"];

function Setup({ d, idn }: { d: Data; idn: Identity }) {
  const { query, update } = useRecords();
  const append = useAppendAudit();
  const [st, setSt] = useState<StepSt[]>(STEPS.map(() => "todo"));
  const [err, setErr] = useState("");
  const [busy, setBusy] = useState(false);
  const mark = (i: number, s: StepSt) => setSt((o) => o.map((x, j) => (j === i ? s : x)));
  const fail = (i: number, msg: string) => { mark(i, "fail"); setErr(msg); setBusy(false); };

  const run = async () => {
    setBusy(true); setErr(""); setSt(STEPS.map(() => "todo"));
    mark(0, "ok");
    mark(1, "busy");
    const r0 = await query.refetch();
    const cur = r0.data?.data;
    if (!cur) return fail(1, "De gegevens konden niet worden gelezen.");
    if (initialized(cur.uroles, cur.users)) { mark(1, "ok"); setBusy(false); return; }
    const { next, uid, oldRole } = initData(cur, idn);
    const drafts: AuditDraft[] = [
      { action: "Eerste installatie gestart", type: "Systeem", coll: "", rid: "", label: `${idn.name} (${idn.email})`, changes: [], test: false },
      ...diffData(cur, next, "Eerste installatie").map((x) => ({ ...x, test: false })),
      { action: "Initiële beheerder toegekend", type: "Systeem", coll: "users", rid: uid, label: `${idn.name} (${idn.email})`, changes: [{ f: "Rol", o: oldRole || "—", n: ADMIN_NAME }], test: false },
    ];
    mark(1, "ok"); mark(2, "busy"); mark(3, "busy");
    const ok = await update(() => next, "Eerste installatie", { init: true, audit: drafts });
    if (!ok) { mark(2, "fail"); return fail(3, "De installatie kon niet worden opgeslagen. Er is niets afgerond; probeer het opnieuw."); }
    mark(2, "ok"); mark(3, "ok"); mark(4, "busy");
    const r1 = await query.refetch();
    const d1 = r1.data?.data;
    const acc = d1 ? accessOf(d1.uroles, d1.users, idn) : null;
    const pass = !!d1 && !!acc && acc.k === "ok" && acc.role.id === ADMIN_ROLE && ALL_PERMS.every((p) => acc.role.perms.includes(p)) && d1.company.length > 0;
    if (!pass) {
      if (d1) void append(d1, [{ action: "Initialisatie niet voltooid", type: "Systeem", coll: "", rid: "", label: "Controle beheerderstoegang mislukt", changes: [], test: false }]);
      return fail(4, "De controle van de beheerderstoegang is mislukt. De initialisatie is niet afgerond.");
    }
    await append(d1, [{ action: "Initialisatie voltooid", type: "Systeem", coll: "", rid: "", label: `Beheerderstoegang gecontroleerd voor ${idn.email}`, changes: [], test: false }]);
    mark(4, "ok");
    setBusy(false);
  };

  const Icon = ({ s }: { s: StepSt }) => s === "ok" ? <CheckCircle2 className="size-4 text-emerald-700 dark:text-emerald-400" aria-hidden="true" />
    : s === "fail" ? <XCircle className="size-4 text-red-700 dark:text-red-400" aria-hidden="true" />
    : s === "busy" ? <Loader2 className="size-4 animate-spin" aria-hidden="true" /> : <Circle className="size-4 text-muted-foreground" aria-hidden="true" />;
  const label: Record<StepSt, string> = { ok: "gereed", fail: "mislukt", busy: "bezig", todo: "nog niet gestart" };
  return (
    <Frame>
      <div className="grid gap-3 rounded-lg border bg-card p-5">
        <div className="flex items-center gap-2"><ShieldCheck className="size-6" aria-hidden="true" /><h1 className="text-xl font-semibold">Eerste installatie</h1></div>
        <p>De app is nog niet ingericht: er is nog geen actieve {ADMIN_NAME}. Bij de installatie word jij, <b>{idn.name}</b> ({idn.email}), als eerste beheerder geregistreerd met alle rechten.</p>
        <p className="text-sm text-muted-foreground">
          Ontbrekende basisgegevens worden aangevuld{d.company.length ? "" : " (bedrijfsgegevens als ‘Eigen bedrijf’, aan te passen bij Stamdata)"}. Bestaande gebruikers, rollen en rechten blijven behouden.
          {usersOf(d.users, idn).length ? " Je bent al als gebruiker geregistreerd; je rol wordt vervangen door " + ADMIN_NAME + " (één rol per gebruiker)." : ""}
        </p>
        <ol className="grid gap-1.5">
          {STEPS.map((s, i) => <li key={s} className="flex items-center gap-2 text-sm"><Icon s={st[i]} /><span>{s}</span><span className="sr-only">: {label[st[i]]}</span></li>)}
        </ol>
        {err && <p role="alert" className="rounded-md border border-red-300 bg-red-50 p-2 text-sm text-red-900 dark:border-red-800 dark:bg-red-950 dark:text-red-200">{err}</p>}
        <div><Button disabled={busy} onClick={() => void run()}>{busy ? "Bezig met installeren…" : "Installatie uitvoeren"}</Button></div>
      </div>
    </Frame>
  );
}
