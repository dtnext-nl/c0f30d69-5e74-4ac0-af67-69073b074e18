import { useRef, useState, type ReactNode } from "react";
import { toast } from "sonner";
import { AlertTriangle, ArrowLeft, ArrowRight, Check } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { NativeSelect, NativeSelectOption } from "@/components/ui/native-select";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { cn } from "@/lib/utils";
import { cName, digits, emOk, nameOk, reqsFor, type Data, type Supplier } from "@/data/eudr";

export type WizNext = "alg" | "doc" | "sc" | "new";
export interface WizValues {
  name: string; country: string; reg: string; tax: string; address: string; city: string;
  contact: string; email: string; phone: string; comp: string;
  isProducer: string; ownsConc: string; processes: string; chainKnown: string; geo: string; prod: string[];
}
type K = Exclude<keyof WizValues, "prod">;
const EMPTY: WizValues = { name: "", country: "", reg: "", tax: "", address: "", city: "", contact: "", email: "", phone: "", comp: "", isProducer: "", ownsConc: "", processes: "", chainKnown: "", geo: "", prod: [] };
const STEPS: [string, string][] = [["Bedrijfsgegevens", "Wie is de leverancier?"], ["Contact", "Wie is het aanspreekpunt?"], ["EUDR-profiel", "Hoe ziet de keten eruit?"], ["Controle & aanmaken", "Controleer en kies de vervolgstap."]];
const LEN: Partial<Record<K, [number, string]>> = { name: [120, "Bedrijfsnaam"], reg: [50, "Registratienummer"], tax: [50, "Fiscaal nummer"], city: [50, "Plaats"], address: [200, "Adres"], contact: [100, "Contactpersoon"], email: [254, "E-mail"], phone: [30, "Telefoon"], comp: [254, "Compliance e-mail"] };
const PROFILE: [K, string][] = [["isProducer", "Rechtstreekse producent"], ["ownsConc", "Eigen concessies"], ["processes", "Verwerkt hout"], ["chainKnown", "Supply chain bekend"], ["geo", "Geolocatie beschikbaar"]];

const normName = (s: string) => s.toLowerCase().replace(/[.,]/g, " ").replace(/\s+/g, " ").trim();
const normReg = (s: string) => s.toUpperCase().replace(/[\s.\-/]/g, "");
const dupName = (d: Data, v: WizValues) => d.suppliers.find((s) => s.country === v.country && normName(s.name) === normName(v.name));
const dupReg = (d: Data, v: WizValues) => (v.reg ? d.suppliers.find((s) => s.country === v.country && s.reg && normReg(s.reg) === normReg(v.reg)) : undefined);
const dupKey = (v: WizValues) => v.country + "|" + normName(v.name);

interface Err { f: string; m: string }
interface Dup { m: string; id: string; ack: boolean; f: string }
interface Check { errs: Err[]; warns: { f: string; m: string }[]; dup: Dup | null }

function check(d: Data, step: number, v: WizValues, ack: string): Check {
  const errs: Err[] = [], warns: { f: string; m: string }[] = [];
  let dup: Dup | null = null;
  const E = (f: string, m: string) => errs.push({ f, m });
  const W = (f: string, m: string) => warns.push({ f, m });
  const len = (ks: K[]) => ks.forEach((k) => { const l = LEN[k]; if (l && v[k].length > l[0]) E(k, `${l[1]} is maximaal ${l[0]} tekens (nu ${v[k].length}).`); });
  if (step === 0) {
    if (!v.name) E("name", "Bedrijfsnaam is verplicht."); else if (!nameOk(v.name)) E("name", "Bedrijfsnaam moet minimaal 2 tekens en minimaal één letter bevatten.");
    if (!v.country) E("country", "Kies een land.");
    if (!v.reg) E("reg", "Registratienummer is verplicht.");
    if (!v.city) E("city", "Plaats is verplicht.");
    len(["name", "reg", "tax", "city", "address"]);
    if (v.name && v.country) {
      const r = dupReg(d, v);
      if (r) dup = { m: `Registratienummer ${v.reg} is in ${cName(d, v.country)} al vastgelegd bij ${r.name} (${r.id}). Aanmaken is niet mogelijk.`, id: r.id, ack: false, f: "reg" };
      else {
        const n = dupName(d, v);
        if (n && ack !== dupKey(v)) dup = { m: `Er bestaat al een leverancier met deze naam in ${cName(d, v.country)}: ${n.name} (${n.id}).`, id: n.id, ack: true, f: "name" };
      }
    }
  }
  if (step === 1) {
    len(["contact", "email", "phone", "comp"]);
    if (!v.contact) E("contact", "Primaire contactpersoon is verplicht.");
    if (!v.email) E("email", "E-mail is verplicht.");
    if (v.email && !emOk(v.email)) E("email", "E-mail heeft geen geldig formaat (bijv. naam@bedrijf.com).");
    if (v.comp && !emOk(v.comp)) E("comp", "Compliance e-mail heeft geen geldig formaat.");
    if (v.email && v.comp && emOk(v.email) && emOk(v.comp) && v.email.split("@")[1].toLowerCase() !== v.comp.split("@")[1].toLowerCase()) W("comp", "E-mail en compliance e-mail hebben een verschillend domein. Controleer of dit klopt.");
    if (v.phone && !/^[0-9 +\-()]+$/.test(v.phone)) E("phone", "Telefoon: alleen cijfers, spaties, +, - en haakjes.");
    else if (v.phone && digits(v.phone) < 8) E("phone", `Telefoon moet minimaal 8 cijfers bevatten (nu ${digits(v.phone)}).`);
    else if (v.phone && digits(v.phone) > 15) E("phone", "Telefoon mag maximaal 15 cijfers bevatten.");
    if (v.phone && /^[0-9]/.test(v.phone) && v.country && v.country !== "NL") W("phone", "Telefoon zonder landcode: gebruik bij voorkeur het internationale formaat (+…).");
  }
  if (step === 2) {
    PROFILE.forEach(([k, l]) => { if (!v[k]) E(k, `Beantwoord ‘${l}’.`); });
    if (!v.prod.length) E("prod", "Kies minimaal één productieland.");
    if (v.chainKnown === "Nee") W("chainKnown", "Supply chain bekend = Nee blokkeert goedkeuring van deze leverancier.");
    if (v.geo === "Nee") W("geo", "Geolocatie beschikbaar = Nee blokkeert goedkeuring van deze leverancier.");
    if (v.ownsConc === "Ja" && v.chainKnown === "Nee") W("chainKnown", "Tegenstrijdig: met eigen concessies is de herkomst van het hout bekend. Controleer ‘Supply chain bekend’.");
    if (v.isProducer === "Ja" && v.ownsConc === "Nee") W("ownsConc", "Rechtstreekse producent zonder eigen concessies: leg straks de concessiehouder vast als ketenpartner.");
    if (v.isProducer === "Ja" && v.country && !v.prod.includes(v.country)) W("prod", `Rechtstreekse producent = Ja, maar ${cName(d, v.country)} (land leverancier) staat niet bij de productielanden.`);
  }
  return { errs, warns, dup };
}

function preview(d: Data, v: WizValues) {
  const o: string[] = [];
  if (!v.reg) o.push("Registratienummer");
  if (!v.city) o.push("Plaats");
  if (!v.contact || !v.email) o.push("Contactpersoon + e-mail");
  const open = PROFILE.filter(([k]) => !v[k]).length;
  if (open) o.push(`${open} profielvraag/-vragen`);
  if (!v.prod.length) o.push("Productielanden");
  reqsFor(d, "Leverancier", v.country, "").filter((r) => r.mand).forEach((r) => o.push("Document: " + r.name));
  o.push("Ketenpartners (min. één concessiehouder)");
  return o;
}

export function toSupplier(v: WizValues, id: string): Supplier {
  return { id, name: v.name, country: v.country, reg: v.reg, tax: v.tax, address: v.address, city: v.city, contact: v.contact, email: v.email, phone: v.phone, comp: v.comp, prod: v.prod,
    isProducer: v.isProducer as Supplier["isProducer"], ownsConc: v.ownsConc as Supplier["ownsConc"], processes: v.processes as Supplier["processes"], chainKnown: v.chainKnown as Supplier["chainKnown"], geo: v.geo as Supplier["geo"] };
}

export function SupplierWizard({ d, open, onClose, onCreate, canDoc, canChain, onOpenExisting }: {
  d: Data; open: boolean; onClose: () => void; canDoc: boolean; canChain: boolean;
  onCreate: (v: WizValues, self: boolean, next: WizNext) => Promise<boolean>; onOpenExisting: (id: string) => void;
}) {
  const [step, setStep] = useState(0);
  const [v, setV] = useState<WizValues>(EMPTY);
  const [ack, setAck] = useState("");
  const [res, setRes] = useState<Check | null>(null);
  const [confirmClose, setConfirmClose] = useState(false);
  const [ackDup, setAckDup] = useState(false);
  const [self, setSelf] = useState(true);
  const [next, setNext] = useState<WizNext>("alg");
  const [busy, setBusy] = useState(false);
  const [was, setWas] = useState(false);
  const bodyRef = useRef<HTMLFormElement>(null);
  if (open !== was) { setWas(open); if (open) reset(); }
  function reset() { setStep(0); setV(EMPTY); setAck(""); setRes(null); setConfirmClose(false); setAckDup(false); setSelf(true); setNext("alg"); setBusy(false); }
  if (!open) return null;

  const trimmed = (x: WizValues): WizValues => ({ ...x, ...Object.fromEntries((Object.keys(x) as (keyof WizValues)[]).filter((k) => k !== "prod").map((k) => [k, (x[k] as string).trim()])) });
  const set = (k: K, val: string) => { setV((o) => ({ ...o, [k]: val })); if (res?.errs.length || res?.dup) setRes(null); };
  const dirty = Object.values(v).some((x) => (Array.isArray(x) ? x.length : String(x).trim() !== ""));
  const requestClose = () => { if (dirty && !confirmClose) setConfirmClose(true); else onClose(); };
  const warns = step > 0 && step < 3 ? check(d, step, trimmed(v), ack).warns : [];
  const focusFirst = (r: Check) => requestAnimationFrame(() => {
    const f = r.errs[0]?.f ?? r.dup?.f;
    const el = f ? bodyRef.current?.querySelector<HTMLElement>(`[name="${f}"]`) : null;
    (el ?? bodyRef.current?.querySelector<HTMLElement>("#wiz-err"))?.focus();
  });
  const go = (s: number) => { setStep(s); setRes(null); requestAnimationFrame(() => bodyRef.current?.querySelector<HTMLElement>("input:not([type=checkbox]):not([type=radio]),select,input")?.focus()); };
  const nextStep = async () => {
    const t = trimmed(v);
    setV(t);
    if (step < 3) {
      const r = check(d, step, t, ack);
      if (r.errs.length || r.dup) { setRes(r); focusFirst(r); return; }
      go(step + 1);
      return;
    }
    if (dupName(d, t) && !ackDup) { const r = { errs: [{ f: "wAckDup", m: "Bevestig dat dit een andere leverancier is dan de bestaande met dezelfde naam." }], warns: [], dup: null }; setRes(r); focusFirst(r); return; }
    for (let s = 0; s < 3; s++) {
      const r = check(d, s, t, dupName(d, t) && ackDup ? dupKey(t) : ack);
      if (r.errs.length || r.dup) { setStep(s); setRes(r); focusFirst(r); return; }
    }
    setBusy(true);
    const ok = await onCreate(t, t.ownsConc === "Ja" && self && d.roles.some((r) => r.holder && r.active), next);
    setBusy(false);
    if (ok && next === "new") reset();
  };

  const errOf = (f: string) => res?.errs.find((e) => e.f === f)?.m ?? (res?.dup?.f === f ? res.dup.m : undefined);
  const warnOf = (f: string) => warns.find((w) => w.f === f);
  const fieldCls = (f: string) => cn("grid gap-1.5", errOf(f) && "[&_input]:border-red-600 [&_select]:border-red-600", !errOf(f) && warnOf(f) && "[&_input]:border-amber-500 [&_select]:border-amber-500");
  const desc = (f: string) => (errOf(f) ? "wiz-err" : warnOf(f) ? "wiz-warn" : undefined);
  const text = (k: K, l: string, o: { req?: boolean; full?: boolean; type?: string; ph?: string } = {}) => (
    <div key={k} className={cn(fieldCls(k), o.full && "sm:col-span-2")}>
      <Label htmlFor={"w-" + k}>{l}{o.req ? " *" : ""}</Label>
      <Input id={"w-" + k} name={k} type={o.type ?? "text"} placeholder={o.ph} maxLength={(LEN[k]?.[0] ?? 500) + 20} value={v[k]} onChange={(e) => set(k, e.target.value)}
        aria-invalid={!!errOf(k) || undefined} aria-describedby={desc(k)} aria-required={o.req || undefined} />
    </div>
  );
  const select = (k: K, l: string, opts: [string, string][], req?: boolean) => (
    <div key={k} className={fieldCls(k)}>
      <Label htmlFor={"w-" + k}>{l}{req ? " *" : ""}</Label>
      <NativeSelect id={"w-" + k} name={k} className="w-full" value={v[k]} onChange={(e) => set(k, e.target.value)} aria-invalid={!!errOf(k) || undefined} aria-describedby={desc(k)}>
        {opts.map(([o, t]) => <NativeSelectOption key={o} value={o}>{t}</NativeSelectOption>)}
      </NativeSelect>
    </div>
  );
  const countries = d.countries.filter((c) => c.active);
  const yn: [string, string][] = [["", "— nog niet beantwoord —"], ["Ja", "Ja"], ["Nee", "Nee"]];

  let body: ReactNode;
  if (step === 0) body = (
    <div className="grid gap-3 sm:grid-cols-2">
      {text("name", "Bedrijfsnaam", { req: true, full: true, ph: "bijv. Cameroon Hardwood SARL" })}
      {select("country", "Land", [["", "— kies land —"], ...countries.map((c) => [c.id, c.name] as [string, string])], true)}
      {text("reg", "Registratienummer", { req: true, ph: "bijv. RC-12345" })}{text("tax", "Fiscaal nummer")}{text("city", "Plaats", { req: true })}{text("address", "Adres", { full: true })}
    </div>
  );
  else if (step === 1) body = (
    <div className="grid gap-3 sm:grid-cols-2">
      {text("contact", "Primaire contactpersoon", { req: true })}{text("email", "E-mail", { req: true, type: "email" })}{text("phone", "Telefoon", { type: "tel" })}{text("comp", "Compliance e-mail", { type: "email" })}
    </div>
  );
  else if (step === 2) body = (
    <div className="grid gap-3 sm:grid-cols-2">
      {PROFILE.map(([k, l]) => select(k, l, yn, true))}
      <fieldset className={cn("grid gap-1.5 sm:col-span-2 rounded-md", errOf("prod") ? "border border-red-600 p-2" : warnOf("prod") && "border border-amber-500 p-2")} aria-describedby={desc("prod")}>
        <legend className="mb-1 text-sm font-medium">Productielanden *</legend>
        <div className="flex flex-wrap gap-x-4 gap-y-2">
          {countries.map((c) => (
            <label key={c.id} className="flex items-center gap-2 text-sm">
              <input type="checkbox" name="prod" className="size-4 accent-[var(--primary)]" checked={v.prod.includes(c.id)}
                onChange={(e) => setV((o) => ({ ...o, prod: e.target.checked ? [...o.prod, c.id] : o.prod.filter((x) => x !== c.id) }))} />{c.name}
            </label>
          ))}
        </div>
      </fieldset>
    </div>
  );
  else {
    const dup = dupName(d, v);
    const blk = [v.chainKnown === "Nee" && "Supply chain niet bekend", v.geo === "Nee" && "Geolocatie niet beschikbaar"].filter(Boolean) as string[];
    const pv = preview(d, v);
    const holderRole = d.roles.some((r) => r.holder && r.active);
    const KVs = ({ title, items }: { title: string; items: [string, string][] }) => (
      <section aria-label={title}>
        <h3 className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-muted-foreground">{title}</h3>
        <dl className="grid grid-cols-[auto_1fr] gap-x-3 gap-y-1 text-sm">{items.map(([k, x]) => <div key={k} className="contents"><dt className="text-muted-foreground">{k}</dt><dd className="min-w-0 break-words">{x || <span className="italic text-muted-foreground">niet ingevuld</span>}</dd></div>)}</dl>
      </section>
    );
    const opts: [WizNext, string, boolean][] = [["alg", "Dossier openen (tab Algemeen)", true], ["doc", "Direct Supplier Declaration uploaden", canDoc], ["sc", "Direct een ketenpartner toevoegen", canChain], ["new", "Nog een leverancier aanmaken", true]];
    body = (
      <div className="flex flex-col gap-4">
        {dup && (
          <div className={cn("flex flex-wrap items-start gap-3 rounded-md border p-3 text-sm", errOf("wAckDup") ? "border-red-600 bg-red-50 text-red-900 dark:bg-red-950 dark:text-red-200" : "border-red-300 bg-red-50 text-red-900 dark:border-red-800 dark:bg-red-950 dark:text-red-200")}>
            <div className="min-w-0 flex-1">
              <b>Mogelijk dubbel</b>
              <p>{dup.name} ({dup.id}) bestaat al in {cName(d, dup.country)}. Controleer of het echt om een andere leverancier gaat.</p>
              <label className="mt-2 flex items-center gap-2"><input type="checkbox" name="wAckDup" className="size-4" checked={ackDup} onChange={(e) => { setAckDup(e.target.checked); setRes(null); }} aria-invalid={!!errOf("wAckDup") || undefined} aria-describedby={desc("wAckDup")} />Ik bevestig dat dit een <b>andere</b> leverancier is</label>
            </div>
            <Button type="button" size="sm" variant="outline" className="bg-background" onClick={() => onOpenExisting(dup.id)}>Bestaande openen</Button>
          </div>
        )}
        {blk.length > 0 && <p className="rounded-md border border-red-300 bg-red-50 p-3 text-sm text-red-900 dark:border-red-800 dark:bg-red-950 dark:text-red-200"><b>Blokkerend voor goedkeuring:</b> {blk.join(" · ")}. Aanmaken kan wel; goedkeuren pas als dit Ja is.</p>}
        <div className="grid gap-4 sm:grid-cols-3">
          <KVs title="Bedrijfsgegevens" items={[["Bedrijfsnaam", v.name], ["Land", v.country ? cName(d, v.country) : ""], ["Registratienummer", v.reg], ["Plaats", v.city]]} />
          <KVs title="Contact" items={[["Contactpersoon", v.contact], ["E-mail", v.email]]} />
          <KVs title="EUDR-profiel" items={[["Producent", v.isProducer], ["Eigen concessies", v.ownsConc], ["Supply chain bekend", v.chainKnown], ["Geolocatie", v.geo], ["Productielanden", v.prod.map((c) => cName(d, c)).join(", ")]]} />
        </div>
        <section aria-label="Nog aan te vullen na aanmaken">
          <h3 className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-muted-foreground">Nog aan te vullen na aanmaken ({pv.length})</h3>
          <ul className="flex flex-wrap gap-1.5">{pv.map((x) => <li key={x} className="rounded border px-2 py-0.5 text-xs">{x}</li>)}</ul>
        </section>
        <fieldset className="flex flex-col gap-2">
          <legend className="mb-1.5 text-xs font-semibold uppercase tracking-wide text-muted-foreground">Vervolgstap</legend>
          {v.ownsConc === "Ja" && (holderRole ? (
            <label className="flex items-center gap-2 text-sm"><input type="checkbox" className="size-4" checked={self} onChange={(e) => setSelf(e.target.checked)} />Leverancier zelf vastleggen als ketenpartner met rol Concessiehouder</label>
          ) : (
            <p className="rounded-md border border-amber-300 bg-amber-50 p-2 text-sm text-amber-900 dark:border-amber-800 dark:bg-amber-950 dark:text-amber-200">Leverancier zelf vastleggen als concessiehouder is niet beschikbaar: er is geen actieve ketenpartnerrol met kenmerk Concessiehouder. Pas dit aan in Stamdata › Ketenpartnerrollen.</p>
          ))}
          {opts.filter((o) => o[2]).map(([k, l]) => (
            <label key={k} className="flex items-center gap-2 text-sm"><input type="radio" name="wNext" className="size-4" value={k} checked={next === k} onChange={() => setNext(k)} />{l}</label>
          ))}
        </fieldset>
      </div>
    );
  }

  return (
    <Dialog open onOpenChange={(o) => { if (!o) requestClose(); }}>
      <DialogContent className="max-h-[92vh] overflow-y-auto sm:max-w-2xl" onInteractOutside={(e) => e.preventDefault()}>
        {confirmClose ? (
          <>
            <DialogHeader><DialogTitle>Wijzigingen verwerpen?</DialogTitle>
              <DialogDescription>Je hebt al gegevens ingevuld voor <b>{v.name || "een nieuwe leverancier"}</b>. Als je de wizard sluit, gaan deze gegevens verloren.</DialogDescription></DialogHeader>
            <DialogFooter><Button autoFocus onClick={() => setConfirmClose(false)}><ArrowLeft aria-hidden="true" />Terug naar wizard</Button><Button variant="destructive" onClick={() => { onClose(); toast.warning("Nieuwe leverancier niet aangemaakt."); }}>Verwerpen en sluiten</Button></DialogFooter>
          </>
        ) : (
          <>
            <DialogHeader><DialogTitle>Nieuwe leverancier</DialogTitle><DialogDescription>Stap {step + 1} van 4 · {STEPS[step][1]}</DialogDescription></DialogHeader>
            <ol className="grid grid-cols-4 gap-2" aria-label="Stappen">
              {STEPS.map(([t], i) => (
                <li key={t} aria-current={i === step ? "step" : undefined} className="flex flex-col items-center gap-1 text-center">
                  <span aria-hidden="true" className={cn("grid size-7 place-items-center rounded-full text-xs font-semibold", i < step ? "bg-emerald-600 text-white" : i === step ? "bg-primary text-primary-foreground" : "bg-muted")}>{i < step ? <Check className="size-4" /> : i + 1}</span>
                  <span className={cn("text-xs", i === step ? "font-semibold" : "text-muted-foreground")}>{t}<span className="sr-only">{i < step ? " (afgerond)" : ""}</span></span>
                </li>
              ))}
            </ol>
            <form ref={bodyRef} noValidate onSubmit={(e) => { e.preventDefault(); void nextStep(); }} className="flex flex-col gap-4">
              <div>{body}</div>
              {warns.length > 0 && (
                <ul id="wiz-warn" aria-live="polite" className="flex flex-col gap-1.5">
                  {warns.map((w) => <li key={w.m} className="flex items-start gap-2 rounded-md border border-amber-300 bg-amber-50 p-2 text-sm text-amber-900 dark:border-amber-800 dark:bg-amber-950 dark:text-amber-200"><AlertTriangle className="mt-0.5 size-4 shrink-0" aria-hidden="true" />{w.m}</li>)}
                </ul>
              )}
              {res && (res.errs.length > 0 || res.dup) && (
                <div id="wiz-err" role="alert" tabIndex={-1} className="flex flex-col gap-2 rounded-md border border-red-300 bg-red-50 p-3 text-sm text-red-900 outline-none dark:border-red-800 dark:bg-red-950 dark:text-red-200">
                  {res.errs.length > 0 && <div><b>{res.errs.length === 1 ? "1 veld moet worden aangepast" : `${res.errs.length} velden moeten worden aangepast`}</b><ul className="ml-5 list-disc">{res.errs.map((e) => <li key={e.m}>{e.m}</li>)}</ul></div>}
                  {res.dup && (
                    <div className="flex flex-wrap items-center gap-2"><b className="min-w-0 flex-1">{res.dup.m}</b>
                      <Button type="button" size="sm" variant="outline" className="bg-background" onClick={() => onOpenExisting(res.dup!.id)}>Bestaande openen</Button>
                      {res.dup.ack && <Button type="button" size="sm" variant="destructive" onClick={() => { setAck(dupKey(trimmed(v))); setRes(null); go(1); }}>Andere leverancier, toch doorgaan</Button>}
                    </div>
                  )}
                </div>
              )}
              <DialogFooter className="gap-2">
                {step > 0 ? <Button type="button" variant="outline" onClick={() => go(step - 1)}><ArrowLeft aria-hidden="true" />Vorige</Button> : <Button type="button" variant="outline" onClick={requestClose}>Annuleren</Button>}
                <Button type="submit" disabled={busy}>{step < 3 ? <>Volgende<ArrowRight aria-hidden="true" /></> : <><Check aria-hidden="true" />{busy ? "Aanmaken…" : "Leverancier aanmaken"}</>}</Button>
              </DialogFooter>
            </form>
          </>
        )}
      </DialogContent>
    </Dialog>
  );
}
