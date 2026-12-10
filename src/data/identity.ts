import { useQuery } from "@tanstack/react-query";
import { Office365UsersService } from "../../generated";
import { logConnectorFailure } from "@/lib/connector-safety";

/** The signed-in Microsoft Entra ID account, confirmed by the directory (not chosen in the app). */
export interface Identity { objectId: string; name: string; email: string; upn: string }

let verified: Identity | null = null;
/** The verified identity of this session, or null while sign-in is not confirmed. */
export const getIdentity = () => verified;

/** Reads the Entra ID sign-in and the directory profile; both must name the same account. */
export async function resolveIdentity(): Promise<Identity> {
  const { getUser } = await import("@microsoft/managed-apps/auth");
  const user = await getUser();
  const res = await Office365UsersService.MyProfile_V2("id,mail,userPrincipalName,displayName");
  if (!res.success || !res.data) {
    logConnectorFailure("Office365UsersService.MyProfile_V2", "action", res.error);
    throw new Error("Je profiel kon niet worden opgehaald.");
  }
  const p = res.data;
  if (!user.objectId || !p.id || p.id.toLowerCase() !== user.objectId.toLowerCase()) throw new Error("De aanmelding en het profiel horen niet bij hetzelfde account.");
  const upn = (p.userPrincipalName ?? "").trim().toLowerCase();
  const email = (p.mail ?? "").trim().toLowerCase() || upn;
  if (!email) throw new Error("Je account heeft geen e-mailadres.");
  verified = { objectId: user.objectId, name: (p.displayName || user.fullName || email).trim(), email, upn };
  return verified;
}

export function useIdentity() {
  return useQuery({ queryKey: ["eudr", "identity", "v1"], queryFn: resolveIdentity, staleTime: Infinity, gcTime: Infinity, retry: 1 });
}
