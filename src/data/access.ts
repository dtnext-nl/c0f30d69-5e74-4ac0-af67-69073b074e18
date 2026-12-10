import { ALL_PERMS, PERM_LABEL, SECMSG, secOk, type Data, type Perm, type URole, type User } from "./eudr";
import type { Identity } from "./identity";

/** The protected administrator role created at first installation. */
export const ADMIN_ROLE = "SYSTEM_ADMIN";
export const ADMIN_NAME = "System Administrator";
const low = (s: string) => s.trim().toLowerCase();

/** Registered users that belong to this identity (by e-mail; the sign-in name also counts). */
export function usersOf(users: User[], idn: Identity | null): User[] {
  if (!idn) return [];
  const keys = new Set([idn.email, idn.upn].filter(Boolean));
  return users.filter((u) => u.email && keys.has(low(u.email)));
}

/** The app is initialized once a System Administrator role and an active user holding it exist. */
export const initialized = (roles: URole[], users: User[]) => roles.some((r) => r.id === ADMIN_ROLE) && users.some((u) => u.active && u.role === ADMIN_ROLE);

export type Access =
  | { k: "ok"; user: User; role: URole }
  | { k: "uninit" }
  | { k: "unknown" }
  | { k: "dup" }
  | { k: "inactive"; user: User }
  | { k: "norole"; user: User }
  | { k: "repair"; user: User };

/** Decides what the signed-in identity may do, from the user registration in SharePoint. */
export function accessOf(roles: URole[], users: User[], idn: Identity | null): Access {
  if (!initialized(roles, users)) return { k: "uninit" };
  const mine = usersOf(users, idn);
  if (!mine.length) return { k: "unknown" };
  if (mine.length > 1) return { k: "dup" };
  const user = mine[0];
  if (!user.active) return { k: "inactive", user };
  const role = roles.find((r) => r.id === user.role);
  if (user.role === ADMIN_ROLE && role && (!role.active || ALL_PERMS.some((p) => !role.perms.includes(p)))) return { k: "repair", user };
  if (!role || !role.active) return { k: "norole", user };
  return { k: "ok", user, role };
}

export const DENY: Record<Exclude<Access["k"], "ok" | "repair" | "uninit">, string> = {
  unknown: "Je account is niet geregistreerd als gebruiker van deze app.",
  dup: "Je e-mailadres is aan meer dan één gebruiker gekoppeld.",
  inactive: "Je gebruikersaccount in deze app is gedeactiveerd.",
  norole: "Je hebt geen geldige, actieve gebruikersrol.",
};

/** Administrator safeguards that must always hold once the app is initialized. */
export function adminProblems(roles: URole[], users: User[]): string[] {
  const out: string[] = [];
  const r = roles.find((x) => x.id === ADMIN_ROLE);
  if (!r) out.push(`De rol ${ADMIN_NAME} mag niet worden verwijderd.`);
  else {
    if (!r.active) out.push(`De rol ${ADMIN_NAME} moet actief blijven.`);
    if (ALL_PERMS.some((p) => !r.perms.includes(p))) out.push(`De rol ${ADMIN_NAME} moet alle rechten houden; beheerdersrechten kunnen niet worden ingetrokken.`);
  }
  if (!users.some((u) => u.active && u.role === ADMIN_ROLE)) out.push(`Er moet minimaal één actieve ${ADMIN_NAME} blijven. De laatste beheerder kan niet worden verwijderd, gedeactiveerd of een andere rol krijgen.`);
  return out;
}
/** First safeguard that a change breaks (problems that already existed are not blamed on it). */
export function adminBreak(before: { uroles: URole[]; users: User[] }, after: { uroles: URole[]; users: User[] }): string {
  if (!initialized(before.uroles, before.users)) return "";
  const was = new Set(adminProblems(before.uroles, before.users));
  const now = adminProblems(after.uroles, after.users).find((p) => !was.has(p));
  if (now) return `Niet toegestaan: ${now}`;
  if (secOk(before.uroles, before.users) && !secOk(after.uroles, after.users)) return SECMSG;
  return "";
}

/* ---------- write authorization (re-checked for every save) ---------- */
type AnyRec = { id: string } & Record<string, unknown>;
const same = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
interface CollDiff { created: AnyRec[]; updated: { a: AnyRec; b: AnyRec; keys: string[] }[]; deleted: AnyRec[] }
export function diffColl(prev: AnyRec[], next: AnyRec[]): CollDiff {
  const p = new Map(prev.map((x) => [x.id, x])), n = new Map(next.map((x) => [x.id, x]));
  const d: CollDiff = { created: [], updated: [], deleted: [] };
  for (const [id, b] of n) {
    const a = p.get(id);
    if (!a) { d.created.push(b); continue; }
    const keys = [...new Set([...Object.keys(a), ...Object.keys(b)])].filter((k) => !same(a[k], b[k]));
    if (keys.length) d.updated.push({ a, b, keys });
  }
  for (const [id, a] of p) if (!n.has(id)) d.deleted.push(a);
  return d;
}
const SEC = new Set(["users", "uroles"]);
const MASTER = new Set(["company", "countries", "species", "roles", "reqs"]);
/** Rights needed for a change of one collection: every listed group needs at least one of its rights. */
function needs(coll: string, d: CollDiff): Perm[][] {
  const out: Perm[][] = [];
  const add = (...ps: Perm[]) => out.push(ps);
  if (MASTER.has(coll)) { add("adm.master"); return out; }
  switch (coll) {
    case "users": add("adm.security"); break;
    case "uroles":
      if (d.created.length || d.deleted.length || d.updated.some((u) => u.keys.some((k) => k !== "perms"))) add("adm.security");
      if (d.updated.some((u) => u.keys.includes("perms")) || d.created.some((r) => (r.perms as unknown[]).length)) add("adm.rights");
      break;
    case "suppliers": if (d.created.length) add("sup.create"); if (d.updated.length || d.deleted.length) add("sup.edit"); break;
    case "partners": if (d.created.length) add("chain.manage", "sup.create"); if (d.updated.length || d.deleted.length) add("chain.manage"); break;
    case "concessions": case "ops": case "areas": case "areaSpecies": add("src.manage"); break;
    case "docs":
      if (d.created.length) add("doc.upload");
      if (d.updated.some((u) => u.keys.some((k) => ["status", "by", "reason"].includes(k)))) add("doc.review");
      if (d.updated.some((u) => u.keys.some((k) => !["status", "by", "reason"].includes(k)))) add("doc.upload");
      if (d.deleted.length) add("doc.upload", "chain.manage", "src.manage", "sup.edit");
      break;
    case "quals": if (d.created.length || d.deleted.length) add("qual.approve"); if (d.updated.length) add("qual.requal", "qual.approve"); break;
    case "shipments":
      if (d.created.length) add("ship.create");
      if (d.updated.some((u) => u.keys.some((k) => k.startsWith("dds")))) add("ship.dds");
      if (d.updated.some((u) => u.keys.some((k) => !k.startsWith("dds"))) || d.deleted.length) add("ship.edit");
      break;
    case "shipLines": case "allocs": case "routes": add("ship.edit"); break;
    case "controls": add("ship.control"); break;
    case "risks": add("ship.risk"); break;
    case "packs": add("ship.pack"); break;
    case "releases": add("ship.release"); break;
    default: add("adm.master");
  }
  return out;
}

export interface WriteCheck { ok: boolean; reason: string; coll: string }
/** Re-checks a change against the signed-in user's CURRENT rights (users and roles freshly read). */
export function authorize(prev: Data, next: Data, me: User | undefined, roles: URole[], bulkPerm?: Perm): WriteCheck {
  const deny = (reason: string, coll = ""): WriteCheck => ({ ok: false, reason, coll });
  const role = me && me.active ? roles.find((r) => r.id === me.role && r.active) : undefined;
  if (!me || !role) return deny("Geweigerd: je bent niet geregistreerd als actieve gebruiker met een geldige rol.");
  const has = (p: Perm) => role.perms.includes(p);
  for (const coll of Object.keys(next) as (keyof Data)[]) {
    const d = diffColl(prev[coll] as unknown as AnyRec[], next[coll] as unknown as AnyRec[]);
    if (!d.created.length && !d.updated.length && !d.deleted.length) continue;
    if (bulkPerm && !SEC.has(coll) && has(bulkPerm)) continue;
    const miss = needs(coll, d).find((grp) => !grp.some(has));
    if (miss) return deny(`Geweigerd: je rol ${role.name} mist het recht “${PERM_LABEL[miss[0]]}”.`, coll);
  }
  const emails = next.users.map((u) => low(u.email)).filter(Boolean);
  if (new Set(emails).size !== emails.length) return deny("Geweigerd: een e-mailadres mag maar aan één gebruiker gekoppeld zijn.", "users");
  if (next.users.some((u) => u.role && !next.uroles.some((r) => r.id === u.role))) return deny("Geweigerd: iedere gebruiker moet één bestaande gebruikersrol hebben.", "users");
  const br = adminBreak(prev, next);
  if (br) return deny(br, "users");
  return { ok: true, reason: "", coll: "" };
}

/** First installation may only add base data and register the installer as System Administrator. */
export function authorizeInit(prev: Data, next: Data, idn: Identity | null): WriteCheck {
  const deny = (reason: string): WriteCheck => ({ ok: false, reason, coll: "users" });
  if (!idn) return deny("Geweigerd: aanmelding niet bevestigd.");
  if (initialized(prev.uroles, prev.users)) return deny("Geweigerd: de applicatie is al geïnitialiseerd.");
  for (const coll of Object.keys(next) as (keyof Data)[]) {
    if (["company", "uroles", "users"].includes(coll)) continue;
    const d = diffColl(prev[coll] as unknown as AnyRec[], next[coll] as unknown as AnyRec[]);
    if (d.created.length || d.updated.length || d.deleted.length) return deny("Geweigerd: de installatie wijzigt alleen basisgegevens en beheerders.");
  }
  const admins = next.users.filter((u) => u.role === ADMIN_ROLE && u.active);
  if (admins.length !== 1 || usersOf(admins, idn).length !== 1) return deny("Geweigerd: alleen de installateur zelf wordt beheerder.");
  return { ok: true, reason: "", coll: "" };
}

/** Repair of the System Administrator role by an administrator (e.g. after new rights were added to the app). */
export function authorizeRepair(prev: Data, next: Data, me: User | undefined): WriteCheck {
  if (!me || !me.active || me.role !== ADMIN_ROLE) return { ok: false, reason: "Geweigerd: alleen een System Administrator mag de beheerdersrol herstellen.", coll: "uroles" };
  for (const coll of Object.keys(next) as (keyof Data)[]) {
    if (coll === "uroles") continue;
    const d = diffColl(prev[coll] as unknown as AnyRec[], next[coll] as unknown as AnyRec[]);
    if (d.created.length || d.updated.length || d.deleted.length) return { ok: false, reason: "Geweigerd: herstel wijzigt alleen de beheerdersrol.", coll };
  }
  return { ok: true, reason: "", coll: "" };
}
