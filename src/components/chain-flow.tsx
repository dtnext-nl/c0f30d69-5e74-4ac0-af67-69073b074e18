import { useLayoutEffect, useRef, useState } from "react";

export interface FlowNode { id: string; no: string; label: string; name: string }

const BUYER = "__buyer";
const SUPPLIER = "__supplier";

/** Kolommen op basis van de langste weg vanaf het begin van de keten. */
function layout(nodes: FlowNode[], edges: [string, string][]) {
  const ids = nodes.map((n) => n.id);
  const preds = new Map<string, string[]>(ids.map((i) => [i, []]));
  edges.forEach(([a, b]) => preds.get(b)?.push(a));
  const depth = new Map<string, number>(ids.map((i) => [i, 0]));
  for (let it = 0; it < ids.length; it++) {
    let changed = false;
    edges.forEach(([a, b]) => { const v = (depth.get(a) ?? 0) + 1; if (v > (depth.get(b) ?? 0) && v < ids.length) { depth.set(b, v); changed = true; } });
    if (!changed) break;
  }
  const max = Math.max(0, ...depth.values());
  const cols: FlowNode[][] = Array.from({ length: max + 1 }, () => []);
  nodes.forEach((n) => cols[depth.get(n.id) ?? 0].push(n));
  const pos = new Map<string, number>();
  const cmpNo = (a: FlowNode, b: FlowNode) => a.no.localeCompare(b.no, "nl", { numeric: true });
  cols.forEach((col, ci) => {
    const bary = (n: FlowNode) => {
      const ps = (preds.get(n.id) ?? []).map((p) => pos.get(p)).filter((x): x is number => x !== undefined);
      return ps.length ? ps.reduce((s, x) => s + x, 0) / ps.length : Number.POSITIVE_INFINITY;
    };
    if (ci > 0) col.sort((a, b) => bary(a) - bary(b) || cmpNo(a, b)); else col.sort(cmpNo);
    col.forEach((n, i) => pos.set(n.id, i));
  });
  return cols.filter((c) => c.length);
}

/**
 * Handelsketen: partners op dezelfde positie in de keten staan boven elkaar; lijnen volgen
 * de vastgelegde voorganger/opvolger. De leverancier staat altijd vóór de afnemer; elke laatste
 * schakel loopt door naar de leverancier. Is de laatste schakel de leverancier zelf (zelfde naam),
 * dan wordt die schakel als leverancier getoond en verbonden met de afnemer.
 */
export function ChainFlow({ nodes, edges, buyer, supplier, ariaLabel }: { nodes: FlowNode[]; edges: [string, string][]; buyer: string; supplier: string; ariaLabel: string }) {
  const cols = layout(nodes, edges);
  const hasOut = new Set(edges.map(([a]) => a));
  const ends = nodes.filter((n) => !hasOut.has(n.id));
  const key = (s: string) => s.trim().toLowerCase();
  const selfEnd = ends.length === 1 && key(ends[0].name) === key(supplier) ? ends[0].id : "";
  const showSup = !selfEnd;
  const all: [string, string][] = [
    ...edges,
    ...ends.map((n) => [n.id, selfEnd ? BUYER : SUPPLIER] as [string, string]),
    ...(showSup ? [[SUPPLIER, BUYER] as [string, string]] : []),
  ];
  const nameOf = (id: string) => (id === BUYER ? buyer : id === SUPPLIER ? supplier : nodes.find((n) => n.id === id)?.name ?? id);
  const succ = (id: string) => all.filter(([a]) => a === id).map(([, b]) => nameOf(b));

  const wrap = useRef<HTMLDivElement>(null);
  const [paths, setPaths] = useState<{ d: string; k: string }[]>([]);
  const [size, setSize] = useState({ w: 0, h: 0 });
  const sig = JSON.stringify([nodes, edges, buyer, supplier]);

  useLayoutEffect(() => {
    const el = wrap.current;
    if (!el) return;
    const calc = () => {
      const box = el.getBoundingClientRect();
      const at = (id: string) => {
        const n = el.querySelector<HTMLElement>(`[data-node="${CSS.escape(id)}"]`);
        if (!n) return null;
        const r = n.getBoundingClientRect();
        return { l: r.left - box.left + el.scrollLeft, r: r.right - box.left + el.scrollLeft, y: r.top - box.top + el.scrollTop + r.height / 2 };
      };
      const out: { d: string; k: string }[] = [];
      all.forEach(([x, y]) => {
        const a = at(x), b = at(y);
        if (!a || !b) return;
        const back = b.l < a.r;
        const mx = back ? 0 : (a.r + b.l) / 2;
        out.push({ k: `${x}>${y}`, d: back ? `M${a.r},${a.y} L${b.l},${b.y}` : `M${a.r},${a.y} C${mx},${a.y} ${mx},${b.y} ${b.l - 2},${b.y}` });
      });
      setPaths(out);
      setSize({ w: el.scrollWidth, h: el.scrollHeight });
    };
    calc();
    const ro = new ResizeObserver(calc);
    ro.observe(el);
    return () => ro.disconnect();
  }, [sig]);

  const box = "rounded-md border px-3 py-1.5 text-sm max-w-56";
  return (
    <div ref={wrap} className="relative overflow-x-auto rounded-lg border bg-card p-3">
      <svg aria-hidden="true" className="pointer-events-none absolute left-0 top-0 text-muted-foreground" width={size.w} height={size.h}>
        <defs>
          <marker id="cf-arrow" viewBox="0 0 8 8" refX="7" refY="4" markerWidth="7" markerHeight="7" orient="auto"><path d="M0,0 L8,4 L0,8 z" fill="currentColor" /></marker>
        </defs>
        {paths.map((p) => <path key={p.k} d={p.d} fill="none" stroke="currentColor" strokeWidth="1.5" markerEnd="url(#cf-arrow)" />)}
      </svg>
      <ol aria-label={ariaLabel} className="relative flex w-max items-center gap-14">
        {cols.map((col, ci) => (
          <li key={ci} className="flex flex-col gap-3">
            <ul className="flex flex-col gap-3">
              {col.map((n) => (
                <li key={n.id} data-node={n.id} className={`${box} ${n.id === selfEnd ? "border-sky-400 bg-sky-50 dark:bg-sky-950" : "bg-background"}`}>
                  <span className="block text-[11px] uppercase tracking-wide text-muted-foreground">{n.no ? `Nr ${n.no} · ` : ""}{n.label}{n.id === selfEnd ? " · Leverancier" : ""}</span>
                  <span className="block font-medium">{n.name}</span>
                  <span className="sr-only">, levert aan {succ(n.id).join(" en ")}</span>
                </li>
              ))}
            </ul>
          </li>
        ))}
        {showSup && (
          <li>
            <span data-node={SUPPLIER} className={`${box} block border-sky-400 bg-sky-50 dark:bg-sky-950`}>
              <span className="block text-[11px] uppercase tracking-wide text-muted-foreground">Leverancier</span>
              <span className="block font-medium">{supplier}</span>
              <span className="sr-only">, levert aan {buyer}</span>
            </span>
          </li>
        )}
        <li>
          <span data-node={BUYER} className={`${box} block border-primary bg-primary/10`}>
            <span className="block text-[11px] uppercase tracking-wide text-muted-foreground">Afnemer</span>
            <span className="block font-medium">{buyer}</span>
          </span>
        </li>
      </ol>
    </div>
  );
}
