import type { ReactElement } from "react";
import { Database, HomeIcon, ScrollText, ShieldCheck, Ship, type LucideIcon } from "lucide-react";
import { AuditlogPage } from "@/pages/auditlog";
import { HomePage } from "@/pages/home";
import { LeverancierPage } from "@/pages/leverancier";
import { StamdataPage } from "@/pages/stamdata";
import { BeveiligingPage } from "@/pages/beveiliging";
import { ZendingPage, ZendingenPage } from "@/pages/zendingen";

export interface AppRoute {
  /** "/" is the index route; others are paths under the shell. */
  path: string;
  element: ReactElement;
  /** Optional nav metadata — set these only for routes that should appear in a
   *  navbar/sidebar (the shell ships none by default; map over `routes` when you
   *  add one). Omit for detail/utility routes that aren't top-level nav targets. */
  label?: string;
  icon?: LucideIcon;
}

// Single source of truth for routes. Add a page = add ONE entry here.
// `App.tsx` builds <Routes> from this array; when you add a navbar or sidebar,
// map over `routes` (e.g. filter to entries with a `label`) so the router and
// the nav can never drift out of sync. `not-found` is wired in App.tsx.
export const routes: AppRoute[] = [
  { path: "/", element: <HomePage />, label: "Leveranciers & bronnen", icon: HomeIcon },
  { path: "/leveranciers/:id", element: <LeverancierPage /> },
  { path: "/zendingen", element: <ZendingenPage />, label: "Zendingen", icon: Ship },
  { path: "/zendingen/:id", element: <ZendingPage /> },
  { path: "/stamdata", element: <StamdataPage />, label: "Stamdata", icon: Database },
  { path: "/beveiliging", element: <BeveiligingPage />, label: "Beveiliging", icon: ShieldCheck },
  { path: "/auditlog", element: <AuditlogPage />, label: "Auditlog", icon: ScrollText },
];
