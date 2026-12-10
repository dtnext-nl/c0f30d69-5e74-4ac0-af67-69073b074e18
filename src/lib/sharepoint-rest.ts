import { getAccessToken } from "./msal";

export const SITE = "https://dycotrade.sharepoint.com/sites/eudr-due-diligence-c27357-d30acd";
export const SITE_PATH = new URL(SITE).pathname;
const API = `${SITE}/_api/web`;

export type Row = Record<string, unknown>;
export interface Result<T> { success: boolean; data?: T; skipToken?: string; error?: unknown }
export interface ListService {
  getAll(o?: { maxPageSize?: number; skipToken?: string }): Promise<Result<Row[]>>;
  create(r: Row): Promise<Result<Row>>;
  update(id: string, f: Row): Promise<Result<Row>>;
  delete(id: string): Promise<void>;
}

const JSON_HEADERS = { Accept: "application/json;odata=nometadata" };
const JSON_BODY = { ...JSON_HEADERS, "Content-Type": "application/json;odata=nometadata" };
const quote = (v: string) => v.replace(/'/g, "''");

async function call(url: string, init: RequestInit = {}): Promise<Response> {
  const headers = new Headers(init.headers);
  headers.set("Authorization", `Bearer ${await getAccessToken("sharepoint")}`);
  const res = await fetch(url, { ...init, headers });
  if (!res.ok) throw Object.assign(new Error(`SharePoint request failed (${res.status})`), { status: res.status });
  return res;
}

async function attempt<T>(op: () => Promise<Result<T>>): Promise<Result<T>> {
  try {
    return await op();
  } catch (error) {
    return { success: false, error };
  }
}

/** Row fields as the app uses them; the SharePoint item id is exposed as ID. */
const toRow = (r: Row): Row => ({ ...r, ID: r.Id });

/** Item operations on a SharePoint list, addressed by its title. */
export function listService(title: string): ListService {
  const items = `${API}/lists/getbytitle('${quote(title)}')/items`;
  const item = (id: string) => `${items}(${id})`;
  return {
    getAll: ({ maxPageSize = 500, skipToken } = {}) =>
      attempt(async () => {
        const res = await call(skipToken ?? `${items}?$top=${maxPageSize}`, { headers: JSON_HEADERS });
        const body = (await res.json()) as { value: Row[]; "odata.nextLink"?: string; "@odata.nextLink"?: string };
        return { success: true, data: body.value.map(toRow), skipToken: body["odata.nextLink"] ?? body["@odata.nextLink"] };
      }),
    create: (row) =>
      attempt(async () => {
        const res = await call(items, { method: "POST", headers: JSON_BODY, body: JSON.stringify(row) });
        return { success: true, data: toRow((await res.json()) as Row) };
      }),
    update: (id, fields) =>
      attempt(async () => {
        await call(item(id), { method: "POST", headers: { ...JSON_BODY, "X-HTTP-Method": "MERGE", "IF-MATCH": "*" }, body: JSON.stringify(fields) });
        const res = await call(item(id), { headers: JSON_HEADERS });
        return { success: true, data: toRow((await res.json()) as Row) };
      }),
    delete: async (id) => {
      await call(item(id), { method: "POST", headers: { "X-HTTP-Method": "DELETE", "IF-MATCH": "*" } });
    },
  };
}

/** Uploads a file into a folder given by its server-relative path; returns the file's unique id and path. */
export async function uploadToFolder(serverRelativeFolder: string, name: string, bytes: Uint8Array): Promise<{ id: string; path: string }> {
  const url = `${API}/GetFolderByServerRelativePath(decodedurl='${quote(serverRelativeFolder)}')/Files/add(url='${quote(name)}',overwrite=true)`;
  const res = await call(url, { method: "POST", headers: { ...JSON_BODY, "Content-Type": "application/octet-stream" }, body: bytes });
  const file = (await res.json()) as { UniqueId: string; ServerRelativeUrl: string };
  return { id: file.UniqueId, path: file.ServerRelativeUrl };
}

/** Downloads the raw bytes of a file by its unique id. */
export async function downloadFile(uniqueId: string): Promise<ArrayBuffer> {
  if (!/^[0-9a-f-]{36}$/i.test(uniqueId)) throw new Error("Ongeldig bestands-id.");
  const res = await call(`${API}/GetFileById(guid'${uniqueId}')/$value`);
  return res.arrayBuffer();
}
