import { useCallback, useEffect, useLayoutEffect, useRef, useState, type CSSProperties } from "react";
import { useLocation, useNavigate } from "react-router-dom";
import { ArrowLeft, ArrowRight, Compass, X } from "lucide-react";
import { Button } from "@/components/ui/button";
import { Dialog as DialogPrimitive } from "radix-ui"

interface Step {
  title: string;
  body: string;
  /** Route die eerst geopend moet worden. "@dossier" = het eerste leveranciersdossier uit de lijst. */
  path?: string;
  /** data-tour-sleutel van het element dat wordt uitgelicht; leeg = kaart in het midden. */
  target?: string;
}

const STEPS: Step[] = [
  { title: "Welkom bij EUDR due diligence", body: "In deze korte rondleiding zie je hoe je leveranciers en hun houtbronnen kwalificeert, zendingen vrijgeeft en de app beheert. Je kunt de rondleiding altijd opnieuw starten via de knop Rondleiding rechtsboven." },
  { title: "Hoofdmenu", target: "nav", path: "/", body: "Via het menu ga je naar Leveranciers & bronnen, Zendingen, Stamdata, Beveiliging en de Auditlog." },
  { title: "Aangemelde gebruiker", target: "user", path: "/", body: "Hier zie je met welk Microsoft-account je bent aangemeld en welke rol je hebt. Je rol wordt automatisch bepaald door de gebruikersregistratie en bepaalt welke knoppen beschikbaar zijn." },
  { title: "Status van leveranciers", target: "sup-kpi", path: "/", body: "De tegels tonen hoeveel leveranciers onvolledig, geblokkeerd, gereed of goedgekeurd zijn. Klik op een tegel om de lijst daarop te filteren." },
  { title: "Nieuwe leverancier", target: "new-sup", path: "/", body: "Start de wizard in 4 stappen: bedrijfsgegevens, contact, EUDR-profiel en controle. De wizard waarschuwt voor dubbele leveranciers en ontbrekende gegevens." },
  { title: "Leverancierslijst", target: "sup-table", path: "/", body: "Per leverancier zie je de voortgang van Algemeen, Supply chain en Bronnen, het aantal open punten en de geldigheid van de kwalificatie. Klik op een rij om het dossier te openen." },
  { title: "Het leveranciersdossier", target: "sup-tabs", path: "@dossier", body: "Een dossier heeft 4 stappen: Algemeen (bedrijfsgegevens, EUDR-profiel, documenten), Supply chain (ketenpartners met voorganger en opvolger), Bronnen (concessie › operationeel jaar › kapvak › houtsoort) en Kwalificatie (open punten en goedkeuren volgens het vier-ogenprincipe)." },
  { title: "Zendingen", target: "ship-kpi", path: "/zendingen", body: "Een zending koppel je aan een goedgekeurde leverancier. Je legt regels vast, wijst volumes toe aan kapvakken, bepaalt de route, uploadt documenten en voert de EUDR-controles uit." },
  { title: "Nieuwe zending", target: "new-ship", path: "/zendingen", body: "Na de controles bevries je het evidence pack en geeft een tweede gebruiker de zending vrij (vier-ogenprincipe). Een vrijgegeven zending is vergrendeld tot de vrijgave wordt ingetrokken." },
  { title: "Stamdata", target: "master-tabs", path: "/stamdata", body: "Leg hier de bedrijfsgegevens van het eigen bedrijf vast, en beheer landen, houtsoorten, ketenpartnerrollen en documentvereisten. Deze bepalen de keuzelijsten en kwalificatieregels." },
  { title: "Beveiliging", target: "sec", path: "/beveiliging", body: "Beheer gebruikers en gebruikersrollen en bepaal in de rechtenmatrix welke functies elke rol mag uitvoeren." },
  { title: "Auditlog", target: "audit", path: "/auditlog", body: "Elke wijziging wordt automatisch vastgelegd met tijdstip, gebruiker en oude en nieuwe waarde. Het auditlog is alleen-lezen en kan worden geëxporteerd." },
  { title: "Klaar!", target: "tour-btn", body: "Je kunt deze rondleiding op elk moment opnieuw starten via deze knop. Succes met de due diligence!" },
];

const SEEN_KEY = "eudr-tour-seen-v1";
const seen = () => { try { return localStorage.getItem(SEEN_KEY) === "1"; } catch { return true; } };
const markSeen = () => { try { localStorage.setItem(SEEN_KEY, "1"); } catch { /* opslag niet beschikbaar */ } };

const visible = (el: Element) => { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
const find = (key: string) => [...document.querySelectorAll(`[data-tour="${key}"]`)].find(visible) as HTMLElement | undefined;

export function GuidedTour() {
  const nav = useNavigate();
  const { pathname } = useLocation();
  const [i, setI] = useState<number | null>(null);
  const [rect, setRect] = useState<DOMRect | null>(null);
  const [vp, setVp] = useState({ w: window.innerWidth, h: window.innerHeight });
  const opener = useRef<HTMLElement | null>(null);
  const step = i === null ? null : STEPS[i];

  const start = useCallback(() => { opener.current = document.activeElement as HTMLElement | null; setI(0); }, []);
  const close = useCallback(() => { setI(null); setRect(null); markSeen(); }, []);

  /* eerste bezoek: rondleiding automatisch aanbieden */
  useEffect(() => { if (!seen()) { const t = setTimeout(start, 900); return () => clearTimeout(t); } }, [start]);

  /* naar de juiste pagina voor de stap */
  useEffect(() => {
    if (!step?.path) return;
    if (step.path === "@dossier") {
      if (pathname.startsWith("/leveranciers/")) return;
      if (pathname !== "/") { nav("/"); return; }
      let tries = 0;
      const t = setInterval(() => {
        const a = document.querySelector<HTMLAnchorElement>('[data-tour="sup-table"] a[href*="leveranciers/"]');
        if (a) { clearInterval(t); a.click(); } else if (++tries > 30) clearInterval(t);
      }, 100);
      return () => clearInterval(t);
    }
    if (pathname !== step.path) nav(step.path);
  }, [step, pathname, nav]);

  /* doel zoeken (wacht op laden) en positie volgen */
  useLayoutEffect(() => {
    if (!step) return;
    setRect(null);
    if (!step.target) return;
    let el: HTMLElement | undefined;
    let tries = 0;
    const upd = () => { if (el) setRect(el.getBoundingClientRect()); setVp({ w: window.innerWidth, h: window.innerHeight }); };
    const poll = setInterval(() => {
      el = find(step.target!);
      if (el) { clearInterval(poll); el.scrollIntoView({ block: "center", behavior: "smooth" }); setTimeout(upd, 350); upd(); }
      else if (++tries > 40) clearInterval(poll);
    }, 100);
    window.addEventListener("resize", upd);
    window.addEventListener("scroll", upd, true);
    return () => { clearInterval(poll); window.removeEventListener("resize", upd); window.removeEventListener("scroll", upd, true); };
  }, [step, pathname]);

  const pad = 6, W = Math.min(360, vp.w - 24);
  let pos: CSSProperties = { left: (vp.w - W) / 2, top: Math.max(24, vp.h / 2 - 140), width: W };
  if (rect) {
    const below = rect.bottom + pad + 12;
    const top = below + 230 < vp.h ? below : Math.max(12, rect.top - pad - 12 - 230);
    pos = { left: Math.min(Math.max(12, rect.left), vp.w - W - 12), top, width: W };
  }
  const last = i !== null && i === STEPS.length - 1;

  return (
    <>
      <Button data-tour="tour-btn" size="sm" variant="ghost" className="ml-auto text-white hover:bg-white/10 hover:text-white" onClick={start} aria-haspopup="dialog">
        <Compass aria-hidden="true" />Rondleiding
      </Button>
      {step && i !== null && (
        <DialogPrimitive.Root open onOpenChange={(o) => { if (!o) close(); }}>
          <DialogPrimitive.Portal>
          {rect ? (
            <div aria-hidden="true" className="pointer-events-none fixed z-[60] rounded-lg ring-2 ring-primary transition-all duration-200"
              style={{ left: rect.left - pad, top: rect.top - pad, width: rect.width + pad * 2, height: rect.height + pad * 2, boxShadow: "0 0 0 9999px rgb(15 23 42 / 0.55)" }} />
          ) : <DialogPrimitive.Overlay className="fixed inset-0 z-[60] bg-slate-900/55" />}
          <DialogPrimitive.Content onInteractOutside={(e) => e.preventDefault()} onCloseAutoFocus={(e) => { e.preventDefault(); (opener.current ?? find("tour-btn"))?.focus(); }}
            className="fixed z-[61] rounded-lg border bg-popover p-4 text-popover-foreground shadow-xl outline-none" style={pos}>
            <div className="mb-1 flex items-start justify-between gap-2">
              <p className="text-xs text-muted-foreground">Stap {i + 1} van {STEPS.length}</p>
              <Button size="icon-sm" variant="ghost" aria-label="Rondleiding sluiten" onClick={close}><X aria-hidden="true" /></Button>
            </div>
            <DialogPrimitive.Title className="text-base font-semibold">{step.title}</DialogPrimitive.Title>
            <DialogPrimitive.Description className="mt-1 text-sm text-muted-foreground">{step.body}</DialogPrimitive.Description>
            <div className="mt-2 flex gap-1" aria-hidden="true">{STEPS.map((_, k) => <span key={k} className={`h-1 flex-1 rounded-full ${k <= i ? "bg-primary" : "bg-muted"}`} />)}</div>
            <div className="mt-4 flex items-center justify-between gap-2">
              <Button size="sm" variant="ghost" onClick={close}>{last ? "Sluiten" : "Overslaan"}</Button>
              <div className="flex gap-2">
                <Button size="sm" variant="outline" disabled={i === 0} onClick={() => setI(i - 1)}><ArrowLeft aria-hidden="true" />Vorige</Button>
                {last ? <Button size="sm" onClick={close}>Afronden</Button> : <Button size="sm" onClick={() => setI(i + 1)}>Volgende<ArrowRight aria-hidden="true" /></Button>}
              </div>
            </div>
          </DialogPrimitive.Content>
          </DialogPrimitive.Portal>
        </DialogPrimitive.Root>
      )}
    </>
  );
}
