import { NextResponse } from "next/server";
import JSZip from "jszip";
import * as XLSX from "xlsx";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";

type CleanerSummary = {
  cleaner: string;
  total: number;
  byType: Record<string, number>;
  huisdieren: number;
  bedOpmaak: number;
  personnelName: string | null;
  personnelMatched: boolean;
  personnelCheckExcluded: boolean;
  isAgency?: boolean;
  agencyCode?: string;
  members?: CleanerSummary[];
};

type AnalysisPayload = {
  types: string[];
  summary: CleanerSummary[];
};

type NacalculatieHeader = {
  rowIndex: number;
  loonnrColumnIndex: number | null;
  nameColumnIndex: number;
  huisdierenColumnIndex: number;
  bedOpmaakColumnIndex: number;
  typeColumnIndexes: Record<string, number>;
  missingTypes: string[];
};

type NotFoundName = {
  name: string;
  medewerker: string;
  reason: string;
};

type FillResult = {
  fileName: string;
  sheetName: string;
  day: string;
  headerRowNumber: number;
  filledRows: number;
  notFound: NotFoundName[];
  warnings: string[];
  workbookBase64: string;
};

type CellUpdate = {
  rowIndex: number;
  columnIndex: number;
  address: string;
  value: number;
};

const DUTCH_DAY_SHEETS = ["Maandag", "Dinsdag", "Woensdag", "Donderdag", "Vrijdag", "Zaterdag", "Zondag"];
const YOUNGONES_LOONNR_VALUE = "Youngones";
const AGENCY_NACALCULATIE_NAMES: Record<string, string> = {
  PO: "Prime Option",
  PF: "Powerflex",
  PS: "Powerschoon",
};

function normalize(value: unknown): string {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function normalizeLoose(value: unknown): string {
  return String(value ?? "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase()
    .replace(/&/g, "en")
    .replace(/[^a-z0-9]+/g, "");
}

function cellText(value: unknown): string {
  return String(value ?? "").trim();
}

function isBlankLike(value: unknown): boolean {
  const text = cellText(value);
  return text === "" || text === "0";
}

function roundCount(value: number): number {
  return Math.round(value * 1000) / 1000;
}

function isUploadedFile(value: FormDataEntryValue | null): value is File {
  return Boolean(value && typeof value !== "string" && "arrayBuffer" in value);
}

function validateDay(day: string): string {
  const matchedDay = DUTCH_DAY_SHEETS.find((sheetName) => normalize(sheetName) === normalize(day));

  if (!matchedDay) {
    throw new Error("Choose one of these Nacalculatie days: Maandag, Dinsdag, Woensdag, Donderdag, Vrijdag, Zaterdag or Zondag.");
  }

  return matchedDay;
}

function findSelectedDaySheet(workbook: XLSX.WorkBook, requestedDay: string): string | undefined {
  const normalizedRequestedDay = normalize(requestedDay);
  return workbook.SheetNames.find((sheetName) => normalize(sheetName) === normalizedRequestedDay);
}

function isLoonnrHeader(value: unknown): boolean {
  const loose = normalizeLoose(value);
  return loose === "loonnr" || loose === "loonnummer" || loose === "personeelsnummer";
}

function isBedOpmaakHeader(value: unknown): boolean {
  const loose = normalizeLoose(value);
  return loose === "bedopmaak" || loose.includes("bedopmaak");
}

function isHuisdierenHeader(value: unknown): boolean {
  return normalizeLoose(value) === "huisdieren";
}

function houseTypeMatches(summaryType: string, nacalculatieHeader: string): boolean {
  const summary = normalizeLoose(summaryType);
  const header = normalizeLoose(nacalculatieHeader);

  if (!summary || !header) {
    return false;
  }

  return summary === header || header.includes(summary) || summary.includes(header);
}

function findNacalculatieHeader(rows: unknown[][], summaryTypes: string[]): NacalculatieHeader | null {
  let bestCandidate: NacalculatieHeader | null = null;
  let bestScore = -1;

  for (let rowIndex = 0; rowIndex < Math.min(rows.length, 30); rowIndex += 1) {
    const row = rows[rowIndex] ?? [];
    const normalizedCells = row.map(normalize);
    const nameColumnIndex = normalizedCells.findIndex((cell) => cell === "naam");

    if (nameColumnIndex === -1) {
      continue;
    }

    const loonnrColumnIndex = row.findIndex(isLoonnrHeader);
    const huisdierenColumnIndex = row.findIndex(isHuisdierenHeader);
    const bedOpmaakColumnIndex = row.findIndex(isBedOpmaakHeader);

    if (huisdierenColumnIndex === -1 || bedOpmaakColumnIndex === -1) {
      continue;
    }

    const typeColumnIndexes: Record<string, number> = {};
    const missingTypes: string[] = [];

    for (const summaryType of summaryTypes) {
      const typeColumnIndex = row.findIndex((headerCell, columnIndex) => {
        if (columnIndex <= nameColumnIndex) return false;
        if (columnIndex === huisdierenColumnIndex || columnIndex === bedOpmaakColumnIndex) return false;
        return houseTypeMatches(summaryType, cellText(headerCell));
      });

      if (typeColumnIndex === -1) {
        missingTypes.push(summaryType);
      } else {
        typeColumnIndexes[summaryType] = typeColumnIndex;
      }
    }

    const score = summaryTypes.length - missingTypes.length + (rowIndex === 7 ? 2 : 0) + (loonnrColumnIndex !== -1 ? 1 : 0);

    if (score > bestScore) {
      bestScore = score;
      bestCandidate = {
        rowIndex,
        loonnrColumnIndex: loonnrColumnIndex === -1 ? null : loonnrColumnIndex,
        nameColumnIndex,
        huisdierenColumnIndex,
        bedOpmaakColumnIndex,
        typeColumnIndexes,
        missingTypes,
      };
    }
  }

  return bestCandidate;
}

function hasCodePrefix(value: unknown, code: string): boolean {
  const text = normalize(value);
  return text === code.toLowerCase() || text.startsWith(`${code.toLowerCase()} `);
}

function stripCodePrefix(value: unknown, code: string): string {
  return cellText(value).replace(new RegExp(`^${code}\\b[\\s._:;-]*`, "i"), "").trim();
}

function isYoungonesSummaryRow(summaryRow: CleanerSummary): boolean {
  return hasCodePrefix(summaryRow.cleaner, "YO") || hasCodePrefix(summaryRow.personnelName ?? "", "YO");
}

function youngonesNameCandidates(summaryRow: CleanerSummary): string[] {
  const candidates = new Set<string>();
  const values = [summaryRow.cleaner, summaryRow.personnelName ?? ""].filter(Boolean);

  for (const value of values) {
    const text = cellText(value);

    if (!text) {
      continue;
    }

    const stripped = stripCodePrefix(text, "YO");

    if (stripped) {
      candidates.add(stripped);
      const firstWord = stripped.split(/\s+/).find(Boolean);
      if (firstWord) candidates.add(firstWord);
    }

    if (text.includes(",")) {
      const [lastName, firstName] = text.split(",").map((part) => part.trim());
      const strippedFirstName = stripCodePrefix(firstName, "YO");

      if (strippedFirstName) {
        candidates.add(strippedFirstName);
        candidates.add(`${strippedFirstName} ${lastName}`.trim());
        const firstWord = strippedFirstName.split(/\s+/).find(Boolean);
        if (firstWord) candidates.add(firstWord);
      }
    }
  }

  return Array.from(candidates).filter(Boolean);
}

function looseNameMatches(rowName: unknown, candidates: string[]): boolean {
  const normalizedRowName = normalizeLoose(rowName);

  if (!normalizedRowName) {
    return false;
  }

  return candidates.some((candidate) => {
    const normalizedCandidate = normalizeLoose(candidate);

    if (!normalizedCandidate) {
      return false;
    }

    return (
      normalizedCandidate === normalizedRowName ||
      normalizedCandidate.startsWith(normalizedRowName) ||
      normalizedRowName.startsWith(normalizedCandidate)
    );
  });
}

function rowHasAgencyName(row: unknown[], header: NacalculatieHeader, agencyName: string): boolean {
  const target = normalizeLoose(agencyName);
  const candidateIndexes = Array.from(
    new Set(
      [
        header.loonnrColumnIndex ?? 0,
        0,
        1,
        header.nameColumnIndex - 1,
        header.nameColumnIndex,
      ].filter((index) => index >= 0),
    ),
  );

  return candidateIndexes.some((columnIndex) => normalizeLoose(row[columnIndex]) === target);
}

function findAgencyRowIndex(
  rows: unknown[][],
  header: NacalculatieHeader,
  agencyName: string,
  usedRowIndexes: Set<number>,
): number | null {
  const target = normalizeLoose(agencyName);
  const loonnrColumnIndex = header.loonnrColumnIndex ?? 0;

  for (let rowIndex = header.rowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] ?? [];

    if (usedRowIndexes.has(rowIndex)) {
      continue;
    }

    if (normalizeLoose(row[loonnrColumnIndex]) === target && isBlankLike(row[header.nameColumnIndex])) {
      return rowIndex;
    }
  }

  for (let rowIndex = header.rowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] ?? [];

    if (!usedRowIndexes.has(rowIndex) && normalizeLoose(row[loonnrColumnIndex]) === target) {
      return rowIndex;
    }
  }

  for (let rowIndex = header.rowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] ?? [];

    if (!usedRowIndexes.has(rowIndex) && rowHasAgencyName(row, header, agencyName)) {
      return rowIndex;
    }
  }

  return null;
}

function findYoungonesRowIndex(
  rows: unknown[][],
  header: NacalculatieHeader,
  summaryRow: CleanerSummary,
  usedRowIndexes: Set<number>,
): number | null {
  const candidates = youngonesNameCandidates(summaryRow);
  const loonnrColumnIndex = header.loonnrColumnIndex ?? 0;
  const targetLoonnr = normalizeLoose(YOUNGONES_LOONNR_VALUE);

  if (candidates.length === 0) {
    return null;
  }

  for (let rowIndex = header.rowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex] ?? [];

    if (usedRowIndexes.has(rowIndex)) {
      continue;
    }

    if (normalizeLoose(row[loonnrColumnIndex]) !== targetLoonnr) {
      continue;
    }

    if (looseNameMatches(row[header.nameColumnIndex], candidates)) {
      return rowIndex;
    }
  }

  return null;
}

function findTargetRowIndex(
  rows: unknown[][],
  header: NacalculatieHeader,
  summaryRow: CleanerSummary,
  usedRowIndexes: Set<number>,
): number | null {
  const targetAgencyName = summaryRow.agencyCode ? AGENCY_NACALCULATIE_NAMES[summaryRow.agencyCode] : undefined;

  if (targetAgencyName) {
    return findAgencyRowIndex(rows, header, targetAgencyName, usedRowIndexes);
  }

  if (isYoungonesSummaryRow(summaryRow)) {
    return findYoungonesRowIndex(rows, header, summaryRow, usedRowIndexes);
  }

  const targets = [summaryRow.personnelName ?? "", summaryRow.cleaner].filter(Boolean).map(normalizeLoose);

  for (let rowIndex = header.rowIndex + 1; rowIndex < rows.length; rowIndex += 1) {
    const rowName = normalizeLoose(rows[rowIndex]?.[header.nameColumnIndex]);

    if (!usedRowIndexes.has(rowIndex) && rowName && targets.includes(rowName)) {
      return rowIndex;
    }
  }

  return null;
}

function recordCellUpdate(updates: CellUpdate[], rowIndex: number, columnIndex: number, value: number) {
  updates.push({
    rowIndex,
    columnIndex,
    address: XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex }),
    value: roundCount(value),
  });
}

function escapeRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function xmlUnescape(value: string): string {
  return value
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&amp;/g, "&");
}

function readXmlAttribute(tag: string, attributeName: string): string | null {
  const escapedName = escapeRegExp(attributeName);
  const doubleQuoted = tag.match(new RegExp(`\\s${escapedName}="([^"\\r\\n]*)"`, "i"));
  const singleQuoted = tag.match(new RegExp(`\\s${escapedName}='([^'\\r\\n]*)'`, "i"));
  const value = doubleQuoted?.[1] ?? singleQuoted?.[1];
  return value === undefined ? null : xmlUnescape(value);
}

function resolveRelationshipTarget(baseFolder: string, target: string): string {
  if (target.startsWith("/")) {
    return target.replace(/^\/+/, "");
  }

  const pathParts = baseFolder.split("/").filter(Boolean);

  for (const part of target.split("/")) {
    if (!part || part === ".") {
      continue;
    }

    if (part === "..") {
      pathParts.pop();
    } else {
      pathParts.push(part);
    }
  }

  return pathParts.join("/");
}

async function zipText(zip: JSZip, path: string): Promise<string> {
  const entry = zip.file(path);

  if (!entry) {
    throw new Error(`The Nacalculatie workbook is missing ${path}.`);
  }

  return entry.async("string");
}

async function findSheetXmlPathInZip(zip: JSZip, requestedSheetName: string): Promise<string> {
  const workbookXml = await zipText(zip, "xl/workbook.xml");
  const workbookRelsXml = await zipText(zip, "xl/_rels/workbook.xml.rels");
  const relationshipTags = workbookRelsXml.match(/<Relationship\b[^>]*\/?>(?:<\/Relationship>)?/gi) ?? [];
  const relationshipTargets = new Map<string, string>();

  for (const relationshipTag of relationshipTags) {
    const id = readXmlAttribute(relationshipTag, "Id");
    const target = readXmlAttribute(relationshipTag, "Target");

    if (id && target) {
      relationshipTargets.set(id, resolveRelationshipTarget("xl", target));
    }
  }

  const sheetTags = workbookXml.match(/<sheet\b[^>]*\/?>(?:<\/sheet>)?/gi) ?? [];

  for (const sheetTag of sheetTags) {
    const sheetName = readXmlAttribute(sheetTag, "name");

    if (sheetName && normalize(sheetName) === normalize(requestedSheetName)) {
      const relationshipId = readXmlAttribute(sheetTag, "r:id");
      const target = relationshipId ? relationshipTargets.get(relationshipId) : undefined;

      if (!target) {
        throw new Error(`I found the sheet "${requestedSheetName}" but could not resolve its workbook XML path.`);
      }

      return target;
    }
  }

  throw new Error(`I could not find a sheet named "${requestedSheetName}" in the Nacalculatie file.`);
}

function formatNumberForXml(value: number): string {
  return Number.isInteger(value) ? String(value) : String(value).replace(",", ".");
}

function createCellXml(update: CellUpdate): string {
  return `<c r="${update.address}"><v>${formatNumberForXml(update.value)}</v></c>`;
}

function replaceCellWithValue(cellXml: string, update: CellUpdate): string {
  const openingTagMatch = cellXml.match(/^<c\b([^>]*?)(\/)?>(?:[\s\S]*)?$/i);
  let attributes = openingTagMatch?.[1] ?? ` r="${update.address}"`;

  attributes = attributes.replace(/\/\s*$/g, "");
  attributes = attributes.replace(/\s+t=("[^"]*"|'[^']*')/gi, "");

  if (!/\sr=("|')/i.test(attributes)) {
    attributes = ` r="${update.address}"${attributes}`;
  }

  if (update.value === 0) {
    return `<c${attributes}/>`;
  }

  return `<c${attributes}><v>${formatNumberForXml(update.value)}</v></c>`;
}

function applyCellUpdateToRowXml(rowXml: string, update: CellUpdate): string {
  const cellRegex = new RegExp(`<c\\b(?=[^>]*\\br="${escapeRegExp(update.address)}"\\b)[^>]*(?:>[\\s\\S]*?<\\/c>|\\s*\\/>)`, "i");
  const existingCellMatch = rowXml.match(cellRegex);

  if (existingCellMatch) {
    return rowXml.replace(cellRegex, replaceCellWithValue(existingCellMatch[0], update));
  }

  if (update.value === 0) {
    return rowXml;
  }

  const newCellXml = createCellXml(update);

  if (/\/\s*>$/.test(rowXml)) {
    return rowXml.replace(/\/\s*>$/, `>${newCellXml}</row>`);
  }

  const cellTags = Array.from(rowXml.matchAll(/<c\b[^>]*(?:>[\s\S]*?<\/c>|\s*\/>)/gi));

  for (const cellTag of cellTags) {
    const cellAddress = readXmlAttribute(cellTag[0], "r");

    if (!cellAddress) {
      continue;
    }

    const decoded = XLSX.utils.decode_cell(cellAddress);

    if (decoded.c > update.columnIndex) {
      const insertionPoint = cellTag.index ?? rowXml.indexOf(cellTag[0]);
      return `${rowXml.slice(0, insertionPoint)}${newCellXml}${rowXml.slice(insertionPoint)}`;
    }
  }

  return rowXml.replace(/<\/row>\s*$/i, `${newCellXml}</row>`);
}

function createRowXml(rowIndex: number, updates: CellUpdate[]): string {
  const rowNumber = rowIndex + 1;
  const cellXml = updates
    .filter((update) => update.value !== 0)
    .sort((left, right) => left.columnIndex - right.columnIndex)
    .map(createCellXml)
    .join("");

  return cellXml ? `<row r="${rowNumber}">${cellXml}</row>` : "";
}

function insertMissingRowIntoSheetData(sheetXml: string, rowIndex: number, rowXml: string): string {
  if (!rowXml) {
    return sheetXml;
  }

  const rowNumber = rowIndex + 1;
  const sheetDataStart = sheetXml.search(/<sheetData[\s>]/i);
  const sheetDataEnd = sheetXml.search(/<\/sheetData>/i);

  if (sheetDataStart === -1 || sheetDataEnd === -1) {
    return sheetXml;
  }

  const sheetDataXml = sheetXml.slice(sheetDataStart, sheetDataEnd);
  const rowTags = Array.from(sheetDataXml.matchAll(/<row\b[^>]*(?:>[\s\S]*?<\/row>|\s*\/>)/gi));

  for (const rowTag of rowTags) {
    const currentRowNumber = Number(readXmlAttribute(rowTag[0], "r"));

    if (Number.isFinite(currentRowNumber) && currentRowNumber > rowNumber) {
      const insertionPoint = sheetDataStart + (rowTag.index ?? sheetDataXml.indexOf(rowTag[0]));
      return `${sheetXml.slice(0, insertionPoint)}${rowXml}${sheetXml.slice(insertionPoint)}`;
    }
  }

  return `${sheetXml.slice(0, sheetDataEnd)}${rowXml}${sheetXml.slice(sheetDataEnd)}`;
}

function applyCellUpdatesToSheetXml(sheetXml: string, updates: CellUpdate[]): string {
  const updatesByRow = new Map<number, CellUpdate[]>();

  for (const update of updates) {
    const rowUpdates = updatesByRow.get(update.rowIndex) ?? [];
    rowUpdates.push(update);
    updatesByRow.set(update.rowIndex, rowUpdates);
  }

  const sortedRows = Array.from(updatesByRow.entries()).sort(([leftRow], [rightRow]) => leftRow - rightRow);

  for (const [rowIndex, rowUpdates] of sortedRows) {
    const rowNumber = rowIndex + 1;
    const rowRegex = new RegExp(`<row\\b(?=[^>]*\\br="${rowNumber}"\\b)[^>]*(?:>[\\s\\S]*?<\\/row>|\\s*\\/>)`, "i");
    const rowMatch = sheetXml.match(rowRegex);
    const sortedUpdates = rowUpdates.sort((left, right) => left.columnIndex - right.columnIndex);

    if (!rowMatch || rowMatch.index === undefined) {
      sheetXml = insertMissingRowIntoSheetData(sheetXml, rowIndex, createRowXml(rowIndex, sortedUpdates));
      continue;
    }

    let updatedRowXml = rowMatch[0];

    for (const update of sortedUpdates) {
      updatedRowXml = applyCellUpdateToRowXml(updatedRowXml, update);
    }

    sheetXml = `${sheetXml.slice(0, rowMatch.index)}${updatedRowXml}${sheetXml.slice(rowMatch.index + rowMatch[0].length)}`;
  }

  return sheetXml;
}

function patchWorkbookCalculationSettings(workbookXml: string): string {
  const addCalculationAttributes = (tag: string) => {
    let updatedTag = tag
      .replace(/\s+fullCalcOnLoad=("[^"]*"|'[^']*')/i, "")
      .replace(/\s+forceFullCalc=("[^"]*"|'[^']*')/i, "")
      .replace(/\s+calcMode=("[^"]*"|'[^']*')/i, "");

    return updatedTag.replace(/\/>$/i, ' fullCalcOnLoad="1" forceFullCalc="1" calcMode="auto"/>');
  };

  if (/<calcPr\b[^>]*\/>/i.test(workbookXml)) {
    return workbookXml.replace(/<calcPr\b[^>]*\/>/i, addCalculationAttributes);
  }

  return workbookXml.replace(/<\/workbook>\s*$/i, '<calcPr fullCalcOnLoad="1" forceFullCalc="1" calcMode="auto"/></workbook>');
}

async function writeMacroSafeWorkbookBase64(
  originalWorkbookBytes: Uint8Array,
  sheetName: string,
  updates: CellUpdate[],
): Promise<string> {
  const zip = await JSZip.loadAsync(originalWorkbookBytes);
  const targetWorksheetPath = await findSheetXmlPathInZip(zip, sheetName);
  const worksheetXml = await zipText(zip, targetWorksheetPath);
  const workbookXml = await zipText(zip, "xl/workbook.xml");

  zip.file(targetWorksheetPath, applyCellUpdatesToSheetXml(worksheetXml, updates));
  zip.file("xl/workbook.xml", patchWorkbookCalculationSettings(workbookXml));

  return zip.generateAsync({
    type: "base64",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

function outputFileName(originalFileName: string, day: string): string {
  const extension = originalFileName.toLowerCase().endsWith(".xlsm") ? ".xlsm" : ".xlsx";
  const baseName = originalFileName.replace(/\.(xlsx|xlsm|xls)$/i, "");
  return `${baseName} - ingevuld ${day}${extension}`;
}

function parseAnalysisPayload(value: FormDataEntryValue | null): AnalysisPayload {
  if (typeof value !== "string") {
    throw new Error("The generated totals were missing. Run the analysis first, then fill in Nacalculatie.");
  }

  const parsed = JSON.parse(value) as AnalysisPayload;

  if (!Array.isArray(parsed.types) || !Array.isArray(parsed.summary)) {
    throw new Error("The generated totals format was not recognized. Run the analysis again and retry.");
  }

  return parsed;
}

function targetDisplayName(summaryRow: CleanerSummary): string {
  const targetAgencyName = summaryRow.agencyCode ? AGENCY_NACALCULATIE_NAMES[summaryRow.agencyCode] : undefined;

  if (targetAgencyName) {
    return targetAgencyName;
  }

  if (isYoungonesSummaryRow(summaryRow)) {
    const firstCandidate = youngonesNameCandidates(summaryRow)[0] ?? stripCodePrefix(summaryRow.cleaner, "YO") ?? summaryRow.cleaner;
    return `${YOUNGONES_LOONNR_VALUE} ${firstCandidate}`.trim();
  }

  return summaryRow.personnelName ?? summaryRow.cleaner;
}

async function fillNacalculatieWorkbook(
  workbook: XLSX.WorkBook,
  originalWorkbookBytes: Uint8Array,
  fileName: string,
  day: string,
  analysis: AnalysisPayload,
): Promise<FillResult> {
  const sheetName = findSelectedDaySheet(workbook, day);

  if (!sheetName) {
    throw new Error(`I could not find a sheet named "${day}" in the Nacalculatie file.`);
  }

  const worksheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    defval: "",
    blankrows: true,
    raw: false,
  }) as unknown[][];

  const header = findNacalculatieHeader(rows, analysis.types);

  if (!header) {
    throw new Error('I found the selected day sheet, but could not infer the headers "Naam", "Huisdieren" and "Bedopmaak".');
  }

  const notFound: NotFoundName[] = [];
  const warnings: string[] = [];
  let filledRows = 0;
  const cellUpdates: CellUpdate[] = [];

  if (header.missingTypes.length > 0) {
    warnings.push(`No Nacalculatie column was found for: ${header.missingTypes.join(", ")}.`);
  }

  if (header.loonnrColumnIndex === null) {
    warnings.push('No "Loonnr." column was found. PO/PF/PS and Youngones matching used fallback columns.');
  }

  const rowsToFill = analysis.summary.filter((summaryRow) => summaryRow.total > 0 || summaryRow.huisdieren > 0 || summaryRow.bedOpmaak > 0);
  const usedRowIndexes = new Set<number>();

  for (const summaryRow of rowsToFill) {
    const targetAgencyName = summaryRow.agencyCode ? AGENCY_NACALCULATIE_NAMES[summaryRow.agencyCode] : undefined;
    const isYoungones = isYoungonesSummaryRow(summaryRow);
    const targetName = targetDisplayName(summaryRow);
    const rowIndex = findTargetRowIndex(rows, header, summaryRow, usedRowIndexes);

    if (rowIndex === null) {
      notFound.push({
        name: targetName,
        medewerker: summaryRow.cleaner,
        reason: targetAgencyName
          ? `Agency row not found in Loonnr. for ${targetAgencyName}`
          : isYoungones
            ? 'Youngones row not found by Loonnr. + Naam'
            : summaryRow.personnelName
              ? "Name not found in selected Nacalculatie sheet"
              : "No Personeel name was available and no matching cleaner name was found",
      });
      continue;
    }

    usedRowIndexes.add(rowIndex);

    for (const type of analysis.types) {
      const columnIndex = header.typeColumnIndexes[type];

      if (columnIndex !== undefined) {
        recordCellUpdate(cellUpdates, rowIndex, columnIndex, summaryRow.byType[type] ?? 0);
      }
    }

    recordCellUpdate(cellUpdates, rowIndex, header.huisdierenColumnIndex, summaryRow.huisdieren);
    recordCellUpdate(cellUpdates, rowIndex, header.bedOpmaakColumnIndex, summaryRow.bedOpmaak);
    filledRows += 1;
  }

  const workbookBase64 = await writeMacroSafeWorkbookBase64(originalWorkbookBytes, sheetName, cellUpdates);

  return {
    fileName: outputFileName(fileName, day),
    sheetName,
    day,
    headerRowNumber: header.rowIndex + 1,
    filledRows,
    notFound,
    warnings,
    workbookBase64,
  };
}

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const uploadedNacalculatieFile = formData.get("nacalculatieFile");
    const day = validateDay(String(formData.get("day") ?? ""));
    const analysis = parseAnalysisPayload(formData.get("analysisResult"));

    if (!isUploadedFile(uploadedNacalculatieFile)) {
      return NextResponse.json({ error: "Upload the Nacalculatie Excel file first." }, { status: 400 });
    }

    const nacalculatieBytes = new Uint8Array(await uploadedNacalculatieFile.arrayBuffer());
    const workbook = XLSX.read(nacalculatieBytes, {
      type: "array",
      cellDates: true,
      cellNF: true,
      cellStyles: true,
      bookVBA: true,
    });

    const result = await fillNacalculatieWorkbook(workbook, nacalculatieBytes, uploadedNacalculatieFile.name, day, analysis);

    return NextResponse.json(result);
  } catch (error) {
    const message = error instanceof Error ? error.message : "Something went wrong while filling the Nacalculatie file.";
    return NextResponse.json({ error: message }, { status: 400 });
  }
}
