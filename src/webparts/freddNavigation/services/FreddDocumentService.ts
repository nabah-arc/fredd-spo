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
  top: number = 100
): Promise<IFreddDocument[]> {
  const list = sp.web.lists.getByTitle(listTitle);
  const selectFields = [
    "Id", "Title", "FileRef", "FileLeafRef", "ServerUrl",
    "Created", "Modified",
    "DocumentDate", "ExpirationDate",
    "FieldValuesAsText/Author"
  ];
  if (metadataColumnInternalName) {
    selectFields.push(metadataColumnInternalName);
    selectFields.push("FieldValuesAsText/" + metadataColumnInternalName);
    selectFields.push("TaxCatchAll/Id", "TaxCatchAll/Term", "TaxCatchAll/Path");
  }

  const expandFields = ["FieldValuesAsText"];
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
      .filter(({ item, mapped: doc }) => matchesPathFilter(item, doc, metadataColumnInternalName, pathFilter))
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

function unique(values: (string | undefined)[]): string[] {
  const seen: Record<string, true> = {};
  const out: string[] = [];
  for (let i = 0; i < values.length; i++) {
    const v = values[i];
    if (!v) continue;
    const trimmed = String(v).trim();
    if (!trimmed) continue;
    const key = trimmed.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      out.push(trimmed);
    }
  }
  return out;
}

function matchesPathFilter(
  item: Record<string, unknown>,
  doc: IFreddDocument,
  metadataCol: string,
  pathFilter: string
): boolean {
  const filterRaw = pathFilter.trim();
  if (!filterRaw) return true;

  const filterNorm = normalizeTaxonomyText(filterRaw);
  const filterParts = filterRaw.split(":");
  const filterLeaf = filterRaw.indexOf(":") >= 0
    ? filterParts[filterParts.length - 1].trim().toLowerCase()
    : filterRaw.toLowerCase();

  const textValues = item.FieldValuesAsText as Record<string, unknown> | undefined;
  const encodedMetadataCol = metadataCol.replace(/_/g, "_x005f_");
  const metaVal = item[metadataCol];
  const taxCatchAll = item.TaxCatchAll as Array<{ Term?: string; Path?: string }> | undefined;

  const candidates = unique([
    doc.metadataNavigation,
    textValues ? (textValues[metadataCol] as string | undefined) : undefined,
    textValues ? (textValues[encodedMetadataCol] as string | undefined) : undefined,
    typeof metaVal === "string" ? metaVal : undefined,
    metaVal && typeof metaVal === "object" ? (metaVal as { Label?: string }).Label : undefined,
    ...(taxCatchAll && Array.isArray(taxCatchAll)
      ? taxCatchAll.reduce((arr: (string | undefined)[], t: { Term?: string; Path?: string }) => {
          arr.push(t.Term, t.Path);
          return arr;
        }, [])
      : [])
  ]);

  for (let i = 0; i < candidates.length; i++) {
    const c = candidates[i];
    const raw = c.toLowerCase();
    const norm = normalizeTaxonomyText(c);

    if (raw === filterRaw.toLowerCase() || norm === filterNorm) return true;
    if (
      norm.indexOf(filterNorm + ":") === 0 ||
      norm.indexOf(":" + filterNorm + ":") >= 0 ||
      norm.lastIndexOf(":" + filterNorm) === norm.length - (":" + filterNorm).length
    ) return true;
    if (raw === filterLeaf || raw.lastIndexOf(":" + filterLeaf) === raw.length - (":" + filterLeaf).length) return true;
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
  const textValues = item.FieldValuesAsText as Record<string, unknown> | undefined;
  const createdBy = textValues ? (textValues.Author as string | undefined) : undefined;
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
