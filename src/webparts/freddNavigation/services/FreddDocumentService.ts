/**
 * Document library operations for FREDD: list items filtered by metadata path, and file upload.
 * Column that stores the taxonomy path can be a text column or managed metadata (path string).
 */

import { sp } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/folders";
import "@pnp/sp/files";

export interface IFreddDocument {
  id: number;
  title: string;
  name: string;
  serverRelativeUrl: string;
  documentDate?: string;
  metadataNavigation?: string;
  expirationDate?: string;
  approvalStatus?: string;
  created?: string;
  createdBy?: string;
  fileRef?: string;
  [key: string]: unknown;
}

/**
 * Get documents from a library filtered by metadata path prefix.
 * pathFilter: e.g. "East Coast:Massachusetts:Landsdowne-26" — we filter where column starts with or contains path.
 */
export async function getDocuments(
  listTitle: string,
  metadataColumnInternalName: string,
  pathFilter: string | undefined,
  top: number = 100,
  termId?: string
): Promise<IFreddDocument[]> {
  const list = sp.web.lists.getByTitle(listTitle);
  const selectFields = [
    "Id", "Title", "FileRef", "FileLeafRef", "ServerUrl",
    "Created", "Modified",
    "DocumentDate", "ExpirationDate",
    "Author/Title"
  ];
  if (metadataColumnInternalName) {
    selectFields.push(metadataColumnInternalName);
    selectFields.push("FieldValuesAsText/" + metadataColumnInternalName);
    selectFields.push("TaxCatchAll/Id", "TaxCatchAll/Term", "TaxCatchAll/Path");
  }

  const expandFields = ["FieldValuesAsText", "Author"];
  if (metadataColumnInternalName) {
    expandFields.push("TaxCatchAll");
  }

  const query = list.items
    .select(selectFields.join(","))
    .expand(expandFields.join(","))
    .top(top)
    .orderBy("Modified", false);

  const items: Record<string, unknown>[] = await query.get();
  const mapped = items.map((item: Record<string, unknown>) => mapItemToDocument(item, metadataColumnInternalName));

  // Taxonomy values are persisted in different formats (Path, Term, Label|Guid, etc.).
  // Apply a tolerant client-side filter so tree-path selections do not resolve to empty results.
  if (pathFilter && metadataColumnInternalName) {
    return items
      .map((item: Record<string, unknown>, index: number) => ({ item, mapped: mapped[index] }))
      .filter(({ item, mapped: doc }) => matchesPathFilter(item, doc, metadataColumnInternalName, pathFilter, termId))
      .map(({ mapped: doc }) => doc);
  }

  return mapped;
}

function normalizeTaxonomyText(value: string): string {
  return value
    .toLowerCase()
    .replace(/\|/g, ":")
    .replace(/;#/g, ":")
    .replace(/[>\\/]/g, ":")
    .replace(/\s*:\s*/g, ":")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Extract TermGuid from a managed metadata field value.
 * Handles both object form { TermGuid: "..." } and string token form "-1;#Label|Guid" or "Label|Guid".
 */
function extractTermGuid(raw: unknown): string | undefined {
  if (!raw) return undefined;
  if (typeof raw === "object") {
    const guid = (raw as Record<string, unknown>).TermGuid as string | undefined;
    if (guid) return guid.toLowerCase();
  }
  if (typeof raw === "string") {
    const pipeIdx = raw.lastIndexOf("|");
    if (pipeIdx >= 0) {
      const candidate = raw.substring(pipeIdx + 1).replace(/;.*$/, "").trim();
      if (/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(candidate)) {
        return candidate.toLowerCase();
      }
    }
  }
  return undefined;
}

function matchesPathFilter(
  item: Record<string, unknown>,
  doc: IFreddDocument,
  metadataCol: string,
  pathFilter: string,
  termId?: string
): boolean {
  const filterRaw = pathFilter.trim();
  if (!filterRaw) return true;

  // 1. Exact TermGuid match — most reliable, immune to label collisions across paths
  if (termId) {
    const rawColVal = item[metadataCol];
    const guid = extractTermGuid(rawColVal);
    if (guid !== undefined) {
      return guid === termId.toLowerCase();
    }
    // Also try FieldValuesAsText token (sometimes the raw column is not expanded)
    const textValues = item.FieldValuesAsText as Record<string, unknown> | undefined;
    const encodedCol = metadataCol.replace(/_/g, "_x005f_");
    const textToken = textValues
      ? ((textValues[metadataCol] as string | undefined) || (textValues[encodedCol] as string | undefined))
      : undefined;
    const guidFromText = extractTermGuid(textToken);
    if (guidFromText !== undefined) {
      return guidFromText === termId.toLowerCase();
    }
  }

  // 2. Exact full-path match against TaxCatchAll entries
  const taxCatchAll = item.TaxCatchAll as Array<{ Term?: string; Path?: string }> | undefined;
  if (taxCatchAll && Array.isArray(taxCatchAll)) {
    for (let i = 0; i < taxCatchAll.length; i++) {
      const entry = taxCatchAll[i];
      if (entry.Path && entry.Path.trim() === filterRaw) return true;
    }
  }

  // 3. Exact full-path match against the computed display value (also derived from TaxCatchAll[0].Path)
  if (doc.metadataNavigation && doc.metadataNavigation.trim() === filterRaw) return true;

  // 4. Normalized exact match against FieldValuesAsText
  //    (some environments return only the leaf label here — skip if it differs from the full filter)
  const textValues = item.FieldValuesAsText as Record<string, unknown> | undefined;
  const encodedMetadataCol = metadataCol.replace(/_/g, "_x005f_");
  const textDisplay = textValues
    ? ((textValues[metadataCol] as string | undefined) || (textValues[encodedMetadataCol] as string | undefined))
    : undefined;
  if (textDisplay) {
    const norm = normalizeTaxonomyText(textDisplay);
    if (norm === normalizeTaxonomyText(filterRaw)) return true;
  }

  return false;
}

function isJustNumber(val: string): boolean {
  return /^\d+$/.test(val.trim());
}

function getMetadataNavigationDisplay(
  item: Record<string, unknown>,
  metadataCol: string
): string | undefined {
  const taxCatchAll = item.TaxCatchAll as Array<{ Id: number; Term: string; Path?: string }> | undefined;
  if (taxCatchAll && Array.isArray(taxCatchAll) && taxCatchAll.length > 0) {
    const first = taxCatchAll[0];
    if (first.Path && String(first.Path).trim() !== "") {
      return String(first.Path).trim();
    }
    if (first.Term && String(first.Term).trim() !== "") {
      return String(first.Term).trim();
    }
  }

  // Fallback: FieldValuesAsText (may be a WssId number for managed metadata — filtered out)
  const textValues = item.FieldValuesAsText as Record<string, unknown> | undefined;
  const encodedMetadataCol = metadataCol.replace(/_/g, "_x005f_");
  const textDisplay = textValues
    ? (textValues[metadataCol] as string | undefined) || (textValues[encodedMetadataCol] as string | undefined)
    : undefined;
  if (textDisplay && textDisplay.trim() !== "" && !isJustNumber(textDisplay)) {
    return textDisplay.trim();
  }

  // Fallback: raw field value
  const metaVal = item[metadataCol];
  if (typeof metaVal === "string" && metaVal.trim() !== "" && !isJustNumber(metaVal)) {
    return metaVal.trim();
  }
  if (metaVal && typeof metaVal === "object") {
    const label = (metaVal as Record<string, unknown>).Label as string | undefined;
    if (label && String(label).trim() !== "" && !isJustNumber(String(label))) {
      return String(label).trim();
    }
  }

  return undefined;
}

function mapItemToDocument(item: Record<string, unknown>, metadataCol: string): IFreddDocument {
  // Author is expanded as a lookup — read Title directly; FieldValuesAsText.Author returns WssId
  const createdBy = (item.Author as { Title?: string } | undefined)?.Title;
  const metadataStr = getMetadataNavigationDisplay(item, metadataCol);
  return {
    id: item.Id as number,
    title: (item.Title as string) ?? (item.FileLeafRef as string) ?? "",
    name: (item.FileLeafRef as string) ?? (item.Title as string) ?? "",
    serverRelativeUrl: (item.FileRef as string) ?? "",
    metadataNavigation: metadataStr ?? (item[metadataCol] as string),
    documentDate: item.DocumentDate as string,
    expirationDate: item.ExpirationDate as string,
    approvalStatus: item._ApprovalStatus as string,
    created: item.Created as string,
    createdBy: createdBy,
    fileRef: item.FileRef as string
  };
}

/**
 * Check whether a file with the given name already exists in the library root.
 * Used before upload to surface a friendly duplicate-file error.
 */
export async function checkFileExists(listTitle: string, fileName: string): Promise<boolean> {
  const escaped = fileName.replace(/'/g, "''");
  const items = await sp.web.lists.getByTitle(listTitle).items
    .filter(`FileLeafRef eq '${escaped}'`)
    .top(1)
    .select("Id")
    .get();
  return items.length > 0;
}

/**
 * Taxonomy value format for REST API (managed metadata).
 */
export interface ITaxonomyFieldValue {
  __metadata?: { type: string };
  Label: string;
  TermGuid: string;
  WssId: number;
}

export async function uploadDocument(
  listTitle: string,
  file: File,
  folderPath: string | undefined,
  documentDate: string | undefined,
  expirationDate: string | undefined,
  termId: string,
  termLabel: string,
  metadataColumnInternalName: string
): Promise<IFreddDocument> {
  // Resolve the server-relative URL of the library root folder
  const rootFolderData = await sp.web.lists.getByTitle(listTitle).rootFolder
    .select("ServerRelativeUrl")
    .get() as { ServerRelativeUrl: string };
  const rootUrl = rootFolderData.ServerRelativeUrl;
  const targetUrl = folderPath && folderPath.trim()
    ? `${rootUrl}/${folderPath.trim()}`
    : rootUrl;

  // Upload via addUsingPath (supports Overwrite and works with server-relative URLs)
  const fileResult = await sp.web
    .getFolderByServerRelativePath(targetUrl)
    .files.addUsingPath(file.name, file, { Overwrite: true });

  // Get the list item bound to this file and resolve its Id
  const item = await fileResult.file.getItem();
  const itemData = await item.select("Id").get() as { Id: number };
  const itemId = itemData.Id;

  const termLeafLabel = termLabel.indexOf(":") >= 0
    ? termLabel.substring(termLabel.lastIndexOf(":") + 1).trim()
    : termLabel.trim();

  const listItem = sp.web.lists.getByTitle(listTitle).items.getById(itemId);

  const formValues: Array<{ FieldName: string; FieldValue: string }> = [
    {
      FieldName: metadataColumnInternalName,
      FieldValue: `${termLeafLabel}|${termId};`,
    }
  ];

  if (documentDate && documentDate.trim()) {
    const d = new Date(documentDate + "T00:00:00");
    if (!isNaN(d.getTime())) {
      formValues.push({ FieldName: "DocumentDate", FieldValue: `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}` });
    }
  }
  if (expirationDate && expirationDate.trim()) {
    const d = new Date(expirationDate + "T00:00:00");
    if (!isNaN(d.getTime())) {
      formValues.push({ FieldName: "ExpirationDate", FieldValue: `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}` });
    }
  }

  await listItem.validateUpdateListItem(formValues, false);

  // Re-fetch item fields to build the typed return value
  const itemFields = await listItem
    .select("Id", "Title", "FileRef", "FileLeafRef", "Created", "DocumentDate", "ExpirationDate")
    .get() as Record<string, unknown>;
  itemFields[metadataColumnInternalName] = termLabel;

  return mapItemToDocument(itemFields, metadataColumnInternalName);
}
