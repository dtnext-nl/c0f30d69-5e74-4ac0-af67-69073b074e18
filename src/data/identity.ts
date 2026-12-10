import { useQuery } from "@tanstack/react-query";
import { getAccessToken, getAccount } from "@/lib/msal";

/** The signed-in Microsoft Entra ID account, confirmed by the directory (not chosen in the app). */
export interface Identity { objectId: string; name: string; email: string; upn: string }

let verified: Identity | null = null;
/** The verified identity of this session, or null while sign-in is not confirmed. */
export const getIdentity = () => verified;

/** Reads the Entra ID sign-in and the directory profile; both must name the same account. */
export async function resolveIdentity(): Promise<Identity> {
  const account = getAccount();
  const token = await getAccessToken("graph");
  const res = await fetch("https://graph.microsoft.com/v1.0/me?$select=id,mail,userPrincipalName,displayName", { headers: { Authorization: `Bearer ${token}` } });
  if (!res.ok) throw new Error("Je profiel kon niet worden opgehaald.");
  const p = (await res.json()) as { id?: string; mail?: string | null; userPrincipalName?: string | null; displayName?: string | null };
  const objectId = account.localAccountId;
  if (!p.id || !objectId || p.id.toLowerCase() !== objectId.toLowerCase()) throw new Error("De aanmelding en het profiel horen niet bij hetzelfde account.");
  const upn = (p.userPrincipalName ?? "").trim().toLowerCase();
  const email = (p.mail ?? "").trim().toLowerCase() || upn;
  if (!email) throw new Error("Je account heeft geen e-mailadres.");
  verified = { objectId, name: (p.displayName || account.name || email).trim(), email, upn };
  return verified;
}

export function useIdentity() {
  return useQuery({ queryKey: ["eudr", "identity", "v1"], queryFn: resolveIdentity, staleTime: Infinity, gcTime: Infinity, retry: 1 });
}
