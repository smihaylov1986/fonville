import { NextResponse } from "next/server";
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

type AnalysisResult = {
  fileName: string;
  personnelFileName: string;
  sheetName: string;
  personnelSheetName: string;
  headerRowNumber: number;
  typeColumn: string;
  employeeColumn: string;
  huisdierenColumn: string | null;
  bedOpmaakColumn: string | null;
  processedRows: number;
  skippedBlankEmployees: number;
  sharedRows: number;
  agencyTotal: number;
  huisdierenTotal: number;
  bedOpmaakTotal: number;
  personnelRecords: number;
  personnelMatchedRows: number;
  personnelUnmatchedRows: number;
  personnelExcludedRows: number;
  types: string[];
  summary: CleanerSummary[];
};

type AgencyRule = {
  prefix: string;
  company: string;
};

type CleanerTotals = {
  byType: Record<string, number>;
  huisdieren: number;
  bedOpmaak: number;
};

type AgencyBucket = {
  company: string;
  prefix: string;
  totals: CleanerTotals;
  members: Record<string, CleanerTotals>;
};

type PersonnelRecord = {
  planningName: string;
  displayName: string;
  type: string;
};

type PersonnelIndex = {
  fileName: string;
  sheetName: string;
  records: Map<string, PersonnelRecord>;
  usableRecords: number;
};

type BaseCleanerSummary = {
  cleaner: string;
  total: number;
  byType: Record<string, number>;
  huisdieren: number;
  bedOpmaak: number;
  isAgency?: boolean;
  agencyCode?: string;
  members?: BaseCleanerSummary[];
};

type PlanningAnalysisWithoutPersonnel = Omit<
  AnalysisResult,
  | "personnelFileName"
  | "personnelSheetName"
  | "personnelRecords"
  | "personnelMatchedRows"
  | "personnelUnmatchedRows"
  | "personnelExcludedRows"
  | "summary"
> & {
  summary: BaseCleanerSummary[];
};

const PLANNING_SHEET_NAME = "planning";
const PERSONNEL_SHEET_NAME = "personeel";
const TYPE_HEADER = "type";
const HSD_HEADER = "hsd";
const BED_OPMAAK_HEADER = "bed opmaak";
const PERSONNEL_FIRST_NAME_HEADER = "voornaam";
const PERSONNEL_LAST_NAME_HEADER = "naam";
const PERSONNEL_PLANNING_NAME_HEADER = "planning naam";
const EMPLOYEE_HEADERS = new Set(["medewerker", "medewerkers"]);
const PERSONNEL_CHECK_EXCLUDED_AGENCY_CODES = new Set(["PO", "PF", "PS"]);

const AGENCY_RULES: AgencyRule[] = [
  { prefix: "PO", company: "Power Option" },
  { prefix: "PF", company: "Power Flex" },
  { prefix: "PS", company: "Power Schoon" },
];

function normalize(value: unknown): string {
  return String(value ?? "")
    .trim()
    .toLowerCase()
    .replace(/\s+/g, " ");
}

function cellText(value: unknown): string {
  return String(value ?? "").trim();
}

function cellNumber(value: unknown): number {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  if (typeof value === "boolean") {
    return value ? 1 : 0;
  }

  const text = cellText(value);

  if (!text) {
    return 0;
  }

  const normalizedNumber = Number(text.replace(/\s+/g, "").replace(",", "."));

  if (Number.isFinite(normalizedNumber)) {
    return normalizedNumber;
  }

  return 1;
}

function roundCount(value: number): number {
  return Math.round(value * 1000) / 1000;
}

function createTotals(): CleanerTotals {
  return {
    byType: {},
    huisdieren: 0,
    bedOpmaak: 0,
  };
}

function addToTotals(
  target: CleanerTotals,
  type: string,
  houseShare: number,
  huisdierenShare: number,
  bedOpmaakShare: number,
) {
  target.byType[type] = (target.byType[type] ?? 0) + houseShare;
  target.huisdieren += huisdierenShare;
  target.bedOpmaak += bedOpmaakShare;
}

function getAgencyRule(employeeName: string): AgencyRule | null {
  const normalizedEmployee = employeeName.trim().toUpperCase();

  return AGENCY_RULES.find((rule) => normalizedEmployee.startsWith(rule.prefix)) ?? null;
}

function findSheet(workbook: XLSX.WorkBook, normalizedExpectedSheetName: string): string | undefined {
  return (
    workbook.SheetNames.find((sheetName) => normalize(sheetName) === normalizedExpectedSheetName) ??
    workbook.SheetNames.find((sheetName) => normalize(sheetName).includes(normalizedExpectedSheetName))
  );
}

function findPlanningHeaderRow(rows: unknown[][]) {
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const normalizedCells = rows[rowIndex].map(normalize);
    const typeColumnIndex = normalizedCells.findIndex((cell) => cell === TYPE_HEADER);
    const employeeColumnIndex = normalizedCells.findIndex((cell) => EMPLOYEE_HEADERS.has(cell));

    if (typeColumnIndex !== -1 && employeeColumnIndex !== -1) {
      return {
        rowIndex,
        typeColumnIndex,
        employeeColumnIndex,
        huisdierenColumnIndex: normalizedCells.findIndex((cell) => cell === HSD_HEADER),
        bedOpmaakColumnIndex: normalizedCells.findIndex((cell) => cell === BED_OPMAAK_HEADER),
      };
    }
  }

  return null;
}

function findPersonnelColumnIndexes(headerRow: unknown[]) {
  const normalizedCells = headerRow.map(normalize);
  const firstNameColumnIndex = normalizedCells.findIndex((cell) => cell === PERSONNEL_FIRST_NAME_HEADER);
  const lastNameColumnIndex = normalizedCells.findIndex((cell) => cell === PERSONNEL_LAST_NAME_HEADER);
  const planningNameColumnIndex = normalizedCells.findIndex((cell) => cell === PERSONNEL_PLANNING_NAME_HEADER);

  if (firstNameColumnIndex === -1 || lastNameColumnIndex === -1 || planningNameColumnIndex === -1) {
    return null;
  }

  return {
    firstNameColumnIndex,
    lastNameColumnIndex,
    planningNameColumnIndex,
    typeColumnIndex: normalizedCells.findIndex((cell) => cell === TYPE_HEADER),
  };
}

function formatPersonnelName(lastName: string, firstName: string): string {
  const cleanedLastName = lastName.trim();
  const cleanedFirstName = firstName.trim();

  if (cleanedLastName && cleanedFirstName) {
    return `${cleanedLastName}, ${cleanedFirstName}`;
  }

  return cleanedLastName || cleanedFirstName;
}

function toSummaryRow(cleaner: string, totals: CleanerTotals): BaseCleanerSummary {
  const roundedByType = Object.fromEntries(
    Object.entries(totals.byType).map(([type, value]) => [type, roundCount(value)]),
  );

  return {
    cleaner,
    total: roundCount(Object.values(totals.byType).reduce((sum, value) => sum + value, 0)),
    byType: roundedByType,
    huisdieren: roundCount(totals.huisdieren),
    bedOpmaak: roundCount(totals.bedOpmaak),
  };
}

function analyzePlanningSheet(workbook: XLSX.WorkBook, fileName: string): PlanningAnalysisWithoutPersonnel {
  const sheetName = findSheet(workbook, PLANNING_SHEET_NAME);

  if (!sheetName) {
    throw new Error('I could not find a sheet named "Planning".');
  }

  const worksheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    defval: "",
    blankrows: false,
    raw: false,
  }) as unknown[][];

  const header = findPlanningHeaderRow(rows);

  if (!header) {
    throw new Error(
      'I found the Planning sheet, but could not find both headers: "Type" and "Medewerker" / "Medewerkers".',
    );
  }

  const totalsByCleaner: Record<string, CleanerTotals> = {};
  const agencyBuckets: Record<string, AgencyBucket> = {};
  const typeSet = new Set<string>();

  let processedRows = 0;
  let skippedBlankEmployees = 0;
  let sharedRows = 0;

  for (const row of rows.slice(header.rowIndex + 1)) {
    const employeeCell = cellText(row[header.employeeColumnIndex]);

    if (!employeeCell) {
      skippedBlankEmployees += 1;
      continue;
    }

    const type = cellText(row[header.typeColumnIndex]) || "Unknown type";
    const employees = employeeCell
      .split("+")
      .map((employee) => employee.trim())
      .filter(Boolean);

    if (employees.length === 0) {
      skippedBlankEmployees += 1;
      continue;
    }

    const rowShare = 1 / employees.length;
    const huisdierenTotalForRow =
      header.huisdierenColumnIndex === -1 ? 0 : cellNumber(row[header.huisdierenColumnIndex]);
    const bedOpmaakTotalForRow =
      header.bedOpmaakColumnIndex === -1 ? 0 : cellNumber(row[header.bedOpmaakColumnIndex]);
    const huisdierenShare = huisdierenTotalForRow * rowShare;
    const bedOpmaakShare = bedOpmaakTotalForRow * rowShare;

    if (employees.length > 1) {
      sharedRows += 1;
    }

    typeSet.add(type);
    processedRows += 1;

    for (const employee of employees) {
      const agencyRule = getAgencyRule(employee);

      if (agencyRule) {
        agencyBuckets[agencyRule.company] ??= {
          company: agencyRule.company,
          prefix: agencyRule.prefix,
          totals: createTotals(),
          members: {},
        };

        agencyBuckets[agencyRule.company].members[employee] ??= createTotals();
        addToTotals(agencyBuckets[agencyRule.company].totals, type, rowShare, huisdierenShare, bedOpmaakShare);
        addToTotals(
          agencyBuckets[agencyRule.company].members[employee],
          type,
          rowShare,
          huisdierenShare,
          bedOpmaakShare,
        );
        continue;
      }

      totalsByCleaner[employee] ??= createTotals();
      addToTotals(totalsByCleaner[employee], type, rowShare, huisdierenShare, bedOpmaakShare);
    }
  }

  const collator = new Intl.Collator("nl", { numeric: true, sensitivity: "base" });
  const types = Array.from(typeSet).sort(collator.compare);

  const cleanerRows = Object.entries(totalsByCleaner).map(([cleaner, totals]) =>
    toSummaryRow(cleaner, totals),
  );

  const agencyRows = Object.values(agencyBuckets).map((agency) => ({
    ...toSummaryRow(agency.company, agency.totals),
    isAgency: true,
    agencyCode: agency.prefix,
    members: Object.entries(agency.members)
      .map(([cleaner, totals]) => toSummaryRow(cleaner, totals))
      .sort((a, b) => collator.compare(a.cleaner, b.cleaner)),
  }));

  const summary = [...agencyRows, ...cleanerRows].sort((a, b) => {
    if (a.isAgency && !b.isAgency) return -1;
    if (!a.isAgency && b.isAgency) return 1;
    return collator.compare(a.cleaner, b.cleaner);
  });

  return {
    fileName,
    sheetName,
    headerRowNumber: header.rowIndex + 1,
    typeColumn: "Type",
    employeeColumn: "Medewerker",
    huisdierenColumn: header.huisdierenColumnIndex === -1 ? null : "HSD",
    bedOpmaakColumn: header.bedOpmaakColumnIndex === -1 ? null : "Bed opmaak",
    processedRows,
    skippedBlankEmployees,
    sharedRows,
    agencyTotal: roundCount(agencyRows.reduce((sum, row) => sum + row.total, 0)),
    huisdierenTotal: roundCount(summary.reduce((sum, row) => sum + row.huisdieren, 0)),
    bedOpmaakTotal: roundCount(summary.reduce((sum, row) => sum + row.bedOpmaak, 0)),
    types,
    summary,
  };
}

function parsePersonnelSheet(workbook: XLSX.WorkBook, fileName: string): PersonnelIndex {
  const sheetName = findSheet(workbook, PERSONNEL_SHEET_NAME);

  if (!sheetName) {
    throw new Error('I could not find a sheet named "Personeel" in the personnel file.');
  }

  const worksheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(worksheet, {
    header: 1,
    defval: "",
    blankrows: false,
    raw: false,
  }) as unknown[][];

  if (rows.length === 0) {
    throw new Error('The "Personeel" sheet is empty.');
  }

  const columns = findPersonnelColumnIndexes(rows[0]);

  if (!columns) {
    throw new Error('I found the Personeel sheet, but could not find the headers "Voornaam", "Naam" and "Planning Naam" on row 1.');
  }

  const records = new Map<string, PersonnelRecord>();
  let usableRecords = 0;

  for (const row of rows.slice(1)) {
    const planningName = cellText(row[columns.planningNameColumnIndex]);

    if (!planningName) {
      continue;
    }

    const displayName = formatPersonnelName(
      cellText(row[columns.lastNameColumnIndex]),
      cellText(row[columns.firstNameColumnIndex]),
    );

    if (!displayName) {
      continue;
    }

    const key = normalize(planningName);

    if (!records.has(key)) {
      records.set(key, {
        planningName,
        displayName,
        type: columns.typeColumnIndex === -1 ? "" : cellText(row[columns.typeColumnIndex]),
      });
    }

    usableRecords += 1;
  }

  return { fileName, sheetName, records, usableRecords };
}

function shouldExcludePersonnelCheck(summaryRow: { cleaner: string; agencyCode?: string }): boolean {
  if (summaryRow.agencyCode && PERSONNEL_CHECK_EXCLUDED_AGENCY_CODES.has(summaryRow.agencyCode)) {
    return true;
  }

  const normalizedCleaner = summaryRow.cleaner.trim().toUpperCase();

  return Array.from(PERSONNEL_CHECK_EXCLUDED_AGENCY_CODES).some((prefix) => normalizedCleaner.startsWith(prefix));
}

function addPersonnelMatch(
  row: BaseCleanerSummary,
  personnelRecords: Map<string, PersonnelRecord>,
): CleanerSummary {
  const personnelCheckExcluded = shouldExcludePersonnelCheck(row);
  const personnelMatch = personnelCheckExcluded ? null : personnelRecords.get(normalize(row.cleaner)) ?? null;

  return {
    ...row,
    personnelName: personnelMatch?.displayName ?? null,
    personnelMatched: Boolean(personnelMatch),
    personnelCheckExcluded,
    members: row.members?.map((member) => addPersonnelMatch(member, personnelRecords)),
  };
}

function enrichWithPersonnel(
  planningResult: PlanningAnalysisWithoutPersonnel,
  personnelIndex: PersonnelIndex,
): AnalysisResult {
  const summary = planningResult.summary.map((summaryRow) => addPersonnelMatch(summaryRow, personnelIndex.records));
  const topLevelRowsToCheck = summary.filter((row) => !row.personnelCheckExcluded);

  return {
    ...planningResult,
    personnelFileName: personnelIndex.fileName,
    personnelSheetName: personnelIndex.sheetName,
    personnelRecords: personnelIndex.usableRecords,
    personnelMatchedRows: topLevelRowsToCheck.filter((row) => row.personnelMatched).length,
    personnelUnmatchedRows: topLevelRowsToCheck.filter((row) => !row.personnelMatched).length,
    personnelExcludedRows: summary.filter((row) => row.personnelCheckExcluded).length,
    summary,
  };
}

function isUploadedFile(value: FormDataEntryValue | null): value is File {
  return Boolean(value && typeof value !== "string" && "arrayBuffer" in value);
}

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const uploadedPlanningFile = formData.get("planningFile") ?? formData.get("file");
    const uploadedPersonnelFile = formData.get("personnelFile");

    if (!isUploadedFile(uploadedPlanningFile)) {
      return NextResponse.json({ error: "Upload the Planning Excel file first." }, { status: 400 });
    }

    if (!isUploadedFile(uploadedPersonnelFile)) {
      return NextResponse.json({ error: "Upload the Personeel Excel file first." }, { status: 400 });
    }

    const planningBytes = new Uint8Array(await uploadedPlanningFile.arrayBuffer());
    const personnelBytes = new Uint8Array(await uploadedPersonnelFile.arrayBuffer());
    const planningWorkbook = XLSX.read(planningBytes, { type: "array", cellDates: true });
    const personnelWorkbook = XLSX.read(personnelBytes, { type: "array", cellDates: true });
    const planningResult = analyzePlanningSheet(planningWorkbook, uploadedPlanningFile.name);
    const personnelIndex = parsePersonnelSheet(personnelWorkbook, uploadedPersonnelFile.name);
    const result = enrichWithPersonnel(planningResult, personnelIndex);

    return NextResponse.json(result);
  } catch (error) {
    const message = error instanceof Error ? error.message : "Something went wrong while reading the Excel files.";
    return NextResponse.json({ error: message }, { status: 400 });
  }
}
