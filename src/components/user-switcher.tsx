import { getIdentity } from "@/data/identity";
import { usersOf } from "@/data/access";
import type { Data, User } from "@/data/eudr";

const NOBODY: User = { id: "", name: "—", email: "", role: "", active: false };

/** The registered user that belongs to the verified Microsoft sign-in (no manual switching). */
export function useMe(d: Data): User {
  const mine = usersOf(d.users, getIdentity());
  return mine.length === 1 ? mine[0] : NOBODY;
}
