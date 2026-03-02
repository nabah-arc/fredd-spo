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
  const textValues = item.FieldValuesAsText as Record<string, unknown> | undefined;
  const encodedMetadataCol = metadataCol.replace(/_/g, "_x005f_");
  const textDisplay = textValues
    ? (textValues[metadataCol] as string | undefined) || (textValues[encodedMetadataCol] as string | undefined)
    : undefined;
  if (textDisplay && textDisplay.trim() !== "" && !isJustNumber(textDisplay)) {
    return textDisplay.trim();
  }

  const metaVal = item[metadataCol];
  if (typeof metaVal === "string" && metaVal.trim() !== "" && !isJustNumber(metaVal)) {
    return metaVal.trim();
  }

  if (metaVal && typeof metaVal === "object") {
    const obj = metaVal as Record<string, unknown>;
    const label = obj.Label as string | undefined;
    if (label !== undefined && label !== null && String(label).trim() !== "" && !isJustNumber(String(label))) {
      return String(label).trim();
    }

    const wssId = obj.WssId as number | undefined;
    const taxCatchAll = item.TaxCatchAll as Array<{ Id: number; Term: string }> | undefined;
    if (taxCatchAll && Array.isArray(taxCatchAll) && wssId !== undefined) {
      for (let i = 0; i < taxCatchAll.length; i++) {
        const t = taxCatchAll[i];
        if (t && (t.Id === wssId || Number(t.Id) === Number(wssId))) {
          return t.Term || undefined;
        }
      }
    }
  }

  // If the taxonomy field value is null, still fall back to TaxCatchAll
  const taxCatchAll = item.TaxCatchAll as Array<{ Id: number; Term: string; Path?: string }> | undefined;
  if (taxCatchAll && Array.isArray(taxCatchAll) && taxCatchAll.length > 0) {
    const first = taxCatchAll[0];
    if (first.Path && String(first.Path).trim() !== "") {
      return String(first.Path).trim();
    }
    return first.Term || undefined;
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

/**
 * Taxonomy value format for REST API (managed metadata).
 */
export interface ITaxonomyFieldValue {
  __metadata?: { type: string };
  Label: string;
  TermGuid: string;
  WssId: number;
}

function toSharePointDateTime(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const raw = value.trim();
  if (!raw) return undefined;
  const parsed = new Date(raw + "T00:00:00");
  if (isNaN(parsed.getTime())) {
    return undefined;
  }
  return (parsed.getMonth() + 1) + "/" + parsed.getDate() + "/" + parsed.getFullYear();
}

/**
 * Upload a file and set required fields: DocumentDate, ExpirationDate, Metadata_x0020_Navigation (managed metadata).
 * termId = term GUID, termLabel = display path/label (same term set as tree).
 */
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
  const list = sp.web.lists.getByTitle(listTitle);
  const libraryRoot = list.rootFolder;

  const targetFolderPath = folderPath && folderPath.trim() ? folderPath.trim() : "";
  const fullPath = targetFolderPath ? `${targetFolderPath}/${file.name}` : file.name;

  const result = await libraryRoot.files.add(fullPath, file, true);

  const listItemData = await result.file.listItemAllFields
    .select("Id", "Title", "FileRef", "FileLeafRef", "Created", "DocumentDate", "ExpirationDate")
    .get() as Record<string, unknown>;
  const itemId = (listItemData.Id ?? listItemData.ID) as number;

  const termLeafLabel = termLabel.indexOf(":") >= 0
    ? termLabel.substring(termLabel.lastIndexOf(":") + 1).trim()
    : termLabel.trim();

  const normalizedDocumentDate = toSharePointDateTime(documentDate);
  const normalizedExpirationDate = toSharePointDateTime(expirationDate);

  // 1) Taxonomy field: must use item.update() with __metadata object (PnP v2 REST)
  const taxPayload: Record<string, unknown> = {};
  taxPayload[metadataColumnInternalName] = {
    __metadata: { type: "SP.Taxonomy.TaxonomyFieldValue" },
    Label: termLeafLabel,
    TermGuid: termId,
    WssId: "-1"
  };
  await list.items.getById(itemId).update(taxPayload);

  // 2) Date fields: use validateUpdateListItem (reliable for simple field types)
  const formValues: Array<{ FieldName: string; FieldValue: string }> = [];
  if (normalizedDocumentDate) {
    formValues.push({ FieldName: "DocumentDate", FieldValue: normalizedDocumentDate });
  }
  if (normalizedExpirationDate) {
    formValues.push({ FieldName: "ExpirationDate", FieldValue: normalizedExpirationDate });
  }
  if (formValues.length > 0) {
    await list.items.getById(itemId).validateUpdateListItem(formValues, true);
  }

  if (normalizedDocumentDate) listItemData.DocumentDate = normalizedDocumentDate;
  if (normalizedExpirationDate) listItemData.ExpirationDate = normalizedExpirationDate;
  listItemData[metadataColumnInternalName] = termLabel;
  return mapItemToDocument(listItemData, metadataColumnInternalName);
}
