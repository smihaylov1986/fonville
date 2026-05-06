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
  isAgency?: boolean;
  agencyCode?: string;
  members?: CleanerSummary[];
};

type AnalysisResult = {
  fileName: string;
  sheetName: string;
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

const PLANNING_SHEET_NAME = "planning";
const TYPE_HEADER = "type";
const HSD_HEADER = "hsd";
const BED_OPMAAK_HEADER = "bed opmaak";
const EMPLOYEE_HEADERS = new Set(["medewerker", "medewerkers"]);

const AGENCY_RULES: AgencyRule[] = [
  { prefix: "PO", company: "Power Option" },
  { prefix: "PF", company: "Power Flex" },
  { prefix: "PS", company: "Power Schoon" },
  { prefix: "YO", company: "Youngones" },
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

function findPlanningSheet(workbook: XLSX.WorkBook): string | undefined {
  return (
    workbook.SheetNames.find((sheetName) => normalize(sheetName) === PLANNING_SHEET_NAME) ??
    workbook.SheetNames.find((sheetName) => normalize(sheetName).includes(PLANNING_SHEET_NAME))
  );
}

function findHeaderRow(rows: unknown[][]) {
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

function toSummaryRow(cleaner: string, totals: CleanerTotals): CleanerSummary {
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

function analyzePlanningSheet(
  workbook: XLSX.WorkBook,
  fileName: string,
): AnalysisResult {
  const sheetName = findPlanningSheet(workbook);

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

  const header = findHeaderRow(rows);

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

export async function POST(request: Request) {
  try {
    const formData = await request.formData();
    const uploadedFile = formData.get("file");

    if (!uploadedFile || typeof uploadedFile === "string" || !("arrayBuffer" in uploadedFile)) {
      return NextResponse.json({ error: "Upload an Excel file first." }, { status: 400 });
    }

    const file = uploadedFile as File;
    const fileBytes = new Uint8Array(await file.arrayBuffer());
    const workbook = XLSX.read(fileBytes, { type: "array", cellDates: true });
    const result = analyzePlanningSheet(workbook, file.name);

    return NextResponse.json(result);
  } catch (error) {
    const message = error instanceof Error ? error.message : "Something went wrong while reading the Excel file.";
    return NextResponse.json({ error: message }, { status: 400 });
  }
}
