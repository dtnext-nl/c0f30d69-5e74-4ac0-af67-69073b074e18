import { NavLink, Outlet, useLocation } from "react-router-dom";
import { routes } from "@/routes";
import { cn } from "@/lib/utils";
import { TreePine } from "lucide-react";
import { Toaster } from "@/components/ui/sonner";
import { GuidedTour } from "@/components/guided-tour";
import { useRecords } from "@/data/sharepoint";
import { AccessGate, useAccess } from "@/components/access-gate";
import { companyOf } from "@/data/eudr";

/** Visible reminder while new records are automatically flagged as test data. */
function DemoBanner() {
  const { data } = useRecords();
  if (!data || !companyOf(data)?.markTest) return null;
  return (
    <div role="status" className="border-b border-amber-300 bg-amber-50 px-4 py-1.5 text-sm text-amber-900 dark:border-amber-800 dark:bg-amber-950 dark:text-amber-200">
      <b>Demomodus:</b> nieuwe gegevens en de bijbehorende auditregels krijgen het kenmerk Testdata en worden verwijderd met Verwijder testdata.{" "}
      <NavLink to="/stamdata" className="font-medium underline underline-offset-2">Instelling wijzigen</NavLink>
    </div>
  );
}

/** Signed-in user and assigned role (no manual role switching). */
function HeaderUser() {
  const a = useAccess();
  if (a.st !== "ready") return null;
  const role = a.access.k === "ok" ? a.access.role.name : "geen toegang";
  return (
    <p data-tour="user" className="ml-auto truncate text-sm" aria-label={`Aangemeld als ${a.access.k === "ok" ? a.access.user.name : a.idn.name}, rol ${role}`}>
      <span className="font-medium">{a.access.k === "ok" ? a.access.user.name : a.idn.name}</span>
      <span className="text-white/70"> · {role}</span>
    </p>
  );
}

export function AppShell() {
  const { pathname } = useLocation();
  const a = useAccess();
  const ok = a.st === "ready" && a.access.k === "ok";
  return (
    <div className="flex min-h-screen flex-col">
      <a
        href="#werkgebied"
        className="sr-only focus:not-sr-only focus:absolute focus:left-3 focus:top-3 focus:z-50 focus:rounded-md focus:bg-background focus:px-3 focus:py-2 focus:text-foreground focus:outline-2 focus:outline-ring"
      >
        Naar werkgebied
      </a>
      <header className="sticky top-0 z-30 bg-slate-900 text-white">
        <div className="flex h-12 items-center gap-6 px-4">
          <div className="flex items-center gap-2">
            <TreePine className="size-5" aria-hidden="true" />
            <span className="font-semibold tracking-tight">EUDR due diligence</span>
          </div>
          {ok && <nav aria-label="Hoofdnavigatie" data-tour="nav">
            <ul className="flex items-center gap-1 text-sm">
              {routes.filter((r) => r.label).map((r) => (
                <li key={r.path}>
                  <NavLink to={r.path} end={r.path === "/"} className={({ isActive }) => cn("rounded-md px-3 py-1.5 font-medium hover:bg-white/10 focus-visible:outline-2 focus-visible:outline-white", (isActive || (r.path === "/" && pathname.startsWith("/leveranciers"))) && "bg-white/15")}>
                    {r.label}
                  </NavLink>
                </li>
              ))}
            </ul>
          </nav>}
          <HeaderUser />
          {ok && <GuidedTour />}
        </div>
      </header>
      <DemoBanner />
      <main className="flex flex-1 flex-col">
        <AccessGate><Outlet /></AccessGate>
      </main>
      <Toaster />
    </div>
  );
}

export default AppShell;
