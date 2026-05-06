"use client";

import { ChangeEvent, FormEvent, useMemo, useState } from "react";
import styles from "./page.module.css";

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

const numberFormatter = new Intl.NumberFormat("nl-BE", {
  minimumFractionDigits: 0,
  maximumFractionDigits: 2,
});

function formatCount(value: number): string {
  return numberFormatter.format(value);
}

function csvEscape(value: string | number): string {
  const stringValue = String(value);
  return /[",\n;]/.test(stringValue) ? `"${stringValue.replaceAll('"', '""')}"` : stringValue;
}

function personnelDisplay(summaryRow: CleanerSummary): string {
  if (summaryRow.personnelCheckExcluded) {
    return "";
  }

  return summaryRow.personnelName ?? "Niet gevonden";
}

function memberTypeBreakdown(member: CleanerSummary, types: string[]) {
  const parts = types
    .filter((type) => (member.byType[type] ?? 0) > 0)
    .map((type) => `${type}: ${formatCount(member.byType[type] ?? 0)}`);

  if (member.huisdieren > 0) {
    parts.push(`Huisdieren: ${formatCount(member.huisdieren)}`);
  }

  if (member.bedOpmaak > 0) {
    parts.push(`Bed opmaak: ${formatCount(member.bedOpmaak)}`);
  }

  return parts.join(" • ");
}

function rowKey(summaryRow: CleanerSummary): string {
  return `${summaryRow.isAgency ? "agency" : "cleaner"}-${summaryRow.cleaner}`;
}

function rowClassName(summaryRow: CleanerSummary, isSelected = false): string | undefined {
  const classNames = [
    !summaryRow.personnelCheckExcluded && !summaryRow.personnelMatched ? styles.unmatchedRow : undefined,
    isSelected ? styles.selectedRow : undefined,
  ].filter(Boolean);

  return classNames.length > 0 ? classNames.join(" ") : undefined;
}

function valueClassName(value: number, activeClassName: string, extraClassName?: string): string | undefined {
  const classNames = [extraClassName, value > 0 ? activeClassName : undefined].filter(Boolean);
  return classNames.length > 0 ? classNames.join(" ") : undefined;
}

export default function Home() {
  const [planningFile, setPlanningFile] = useState<File | null>(null);
  const [personnelFile, setPersonnelFile] = useState<File | null>(null);
  const [result, setResult] = useState<AnalysisResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [selectedRowKey, setSelectedRowKey] = useState<string | null>(null);

  const typeTotals = useMemo(() => {
    if (!result) return {};

    return result.types.reduce<Record<string, number>>((totals, type) => {
      totals[type] = result.summary.reduce((sum, row) => sum + (row.byType[type] ?? 0), 0);
      return totals;
    }, {});
  }, [result]);

  const grandTotal = useMemo(() => {
    if (!result) return 0;
    return result.summary.reduce((sum, row) => sum + row.total, 0);
  }, [result]);

  const huisdierenTotal = useMemo(() => {
    if (!result) return 0;
    return result.summary.reduce((sum, row) => sum + row.huisdieren, 0);
  }, [result]);

  const bedOpmaakTotal = useMemo(() => {
    if (!result) return 0;
    return result.summary.reduce((sum, row) => sum + row.bedOpmaak, 0);
  }, [result]);

  function toggleSelectedRow(key: string) {
    setSelectedRowKey((currentKey) => (currentKey === key ? null : key));
  }

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();

    if (!planningFile) {
      setError("Choose the Planning Excel file first.");
      return;
    }

    if (!personnelFile) {
      setError("Choose the Personeel Excel file first.");
      return;
    }

    const formData = new FormData();
    formData.append("planningFile", planningFile);
    formData.append("personnelFile", personnelFile);

    setIsLoading(true);
    setError(null);
    setResult(null);
    setSelectedRowKey(null);

    try {
      const response = await fetch("/api/analyze", {
        method: "POST",
        body: formData,
      });

      const payload = await response.json();

      if (!response.ok) {
        throw new Error(payload.error ?? "The files could not be analyzed.");
      }

      setResult(payload);
    } catch (caughtError) {
      setError(caughtError instanceof Error ? caughtError.message : "The files could not be analyzed.");
    } finally {
      setIsLoading(false);
    }
  }

  function downloadCsv() {
    if (!result) return;

    const header = [
      "Niveau",
      "Naam, Voornaam",
      "Medewerker / Uitzendbureau",
      ...result.types,
      "Huisdieren",
      "Bed opmaak",
      "Totaal",
    ];
    const rows = result.summary.flatMap((summaryRow) => {
      const mainRow = [
        summaryRow.isAgency ? "Uitzendbureau totaal" : "Medewerker",
        personnelDisplay(summaryRow),
        summaryRow.isAgency && summaryRow.agencyCode
          ? `${summaryRow.cleaner} (${summaryRow.agencyCode})`
          : summaryRow.cleaner,
        ...result.types.map((type) => formatCount(summaryRow.byType[type] ?? 0)),
        formatCount(summaryRow.huisdieren),
        formatCount(summaryRow.bedOpmaak),
        formatCount(summaryRow.total),
      ];

      const memberRows = summaryRow.members?.map((member) => [
        "Uitzendbureau medewerker",
        personnelDisplay(member),
        member.cleaner,
        ...result.types.map((type) => formatCount(member.byType[type] ?? 0)),
        formatCount(member.huisdieren),
        formatCount(member.bedOpmaak),
        formatCount(member.total),
      ]);

      return [mainRow, ...(memberRows ?? [])];
    });

    const totalRow = [
      "Totaal",
      "",
      "Totaal",
      ...result.types.map((type) => formatCount(typeTotals[type] ?? 0)),
      formatCount(huisdierenTotal),
      formatCount(bedOpmaakTotal),
      formatCount(grandTotal),
    ];

    const csv = [header, ...rows, totalRow]
      .map((row) => row.map(csvEscape).join(";"))
      .join("\n");

    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "cleaning-summary.csv";
    link.click();
    URL.revokeObjectURL(url);
  }

  return (
    <main className={styles.main}>
      <section className={styles.hero}>
        <p className={styles.eyebrow}>Planning analyzer</p>
        <h1>Totals per cleaner and house type</h1>
        <p className={styles.description}>
          Upload your Planning Excel file and your Personeel Excel file. The app counts houses, Huisdieren and Bed
          opmaak totals, then matches each non-excluded cleaner with the Personeel sheet by Planning Naam. Rows without
          a Personeel match are marked light red. PO, PF and PS agency rows are excluded from this matching rule.
        </p>
      </section>

      <form className={styles.uploadCard} onSubmit={handleSubmit}>
        <label className={styles.fileLabel}>
          Planning Excel file
          <input
            type="file"
            accept=".xlsx,.xls,.xlsm"
            onChange={(event: ChangeEvent<HTMLInputElement>) => {
              setPlanningFile(event.target.files?.[0] ?? null);
              setError(null);
              setResult(null);
              setSelectedRowKey(null);
            }}
          />
        </label>

        <label className={styles.fileLabel}>
          Personeel Excel file
          <input
            type="file"
            accept=".xlsx,.xls,.xlsm"
            onChange={(event: ChangeEvent<HTMLInputElement>) => {
              setPersonnelFile(event.target.files?.[0] ?? null);
              setError(null);
              setResult(null);
              setSelectedRowKey(null);
            }}
          />
        </label>

        <button className={styles.primaryButton} type="submit" disabled={!planningFile || !personnelFile || isLoading}>
          {isLoading ? "Analyzing..." : "Analyze files"}
        </button>
      </form>

      {error && <div className={styles.errorBox}>{error}</div>}

      {result && (
        <section className={styles.results}>
          <div className={styles.resultsHeader}>
            <div>
              <p className={styles.eyebrow}>Results</p>
              <h2>{result.fileName}</h2>
              <p className={styles.resultSubline}>Personeel file: {result.personnelFileName}</p>
            </div>
            <button className={styles.secondaryButton} type="button" onClick={downloadCsv}>
              Download CSV
            </button>
          </div>

          <div className={styles.statsGrid}>
            <article>
              <span>Planning sheet</span>
              <strong>{result.sheetName}</strong>
            </article>
            <article>
              <span>Personeel sheet</span>
              <strong>{result.personnelSheetName}</strong>
            </article>
            <article>
              <span>Personeel records</span>
              <strong>{formatCount(result.personnelRecords)}</strong>
            </article>
            <article>
              <span>Personeel matched</span>
              <strong>{formatCount(result.personnelMatchedRows)}</strong>
            </article>
            <article>
              <span>Personeel not found</span>
              <strong>{formatCount(result.personnelUnmatchedRows)}</strong>
            </article>
            <article>
              <span>Excluded checks</span>
              <strong>{formatCount(result.personnelExcludedRows)}</strong>
            </article>
            <article>
              <span>Cleaned houses</span>
              <strong>{formatCount(result.processedRows)}</strong>
            </article>
            <article>
              <span>Uitzendbureau total (PO/PF/PS)</span>
              <strong>{formatCount(result.agencyTotal)}</strong>
            </article>
            <article>
              <span>Huisdieren</span>
              <strong>{formatCount(huisdierenTotal)}</strong>
            </article>
            <article>
              <span>Bed opmaak</span>
              <strong>{formatCount(bedOpmaakTotal)}</strong>
            </article>
            <article>
              <span>Blank cleaner rows skipped</span>
              <strong>{formatCount(result.skippedBlankEmployees)}</strong>
            </article>
            <article>
              <span>Shared rows</span>
              <strong>{formatCount(result.sharedRows)}</strong>
            </article>
          </div>

          <div className={styles.legend} aria-label="Table color legend">
            <span><i className={styles.legendCleaned}></i> Cleaned houses</span>
            <span><i className={styles.legendHuisdieren}></i> Huisdieren</span>
            <span><i className={styles.legendBedOpmaak}></i> Bed opmaak</span>
            <span><i className={styles.legendTotal}></i> Totaal</span>
          </div>

          <div className={styles.tableWrap}>
            <table className={styles.resultTable}>
              <colgroup>
                <col className={styles.colPersonnel} />
                <col className={styles.colEmployee} />
                {result.types.map((type) => (
                  <col key={`col-${type}`} className={styles.colNumber} />
                ))}
                <col className={styles.colWideNumber} />
                <col className={styles.colWideNumber} />
                <col className={styles.colNumber} />
              </colgroup>
              <thead>
                <tr>
                  <th>Naam, Voornaam</th>
                  <th>Medewerker / Uitzendbureau</th>
                  {result.types.map((type) => (
                    <th key={type}>{type}</th>
                  ))}
                  <th>Huisdieren</th>
                  <th>Bed opmaak</th>
                  <th>Totaal</th>
                </tr>
              </thead>
              <tbody>
                {result.summary.map((summaryRow) => {
                  const currentRowKey = rowKey(summaryRow);
                  const isSelected = selectedRowKey === currentRowKey;

                  return (
                    <tr
                      key={currentRowKey}
                      className={rowClassName(summaryRow, isSelected)}
                      aria-selected={isSelected}
                      tabIndex={0}
                      title="Klik om deze rij te markeren"
                      onClick={() => toggleSelectedRow(currentRowKey)}
                      onKeyDown={(event) => {
                        if (event.key === "Enter" || event.key === " ") {
                          event.preventDefault();
                          toggleSelectedRow(currentRowKey);
                        }
                      }}
                    >
                    <td
                      className={styles.personnelCell}
                      title={summaryRow.personnelCheckExcluded ? "" : summaryRow.personnelName ?? "Niet gevonden"}
                    >
                      {summaryRow.personnelCheckExcluded ? "—" : summaryRow.personnelName ?? "Niet gevonden"}
                    </td>
                    <th
                      className={summaryRow.isAgency ? styles.agencyHeaderCell : undefined}
                      title={summaryRow.cleaner}
                    >
                      {summaryRow.isAgency ? (
                        <details className={styles.memberDetails}>
                          <summary>
                            <span>{summaryRow.cleaner}</span>
                            <small>
                              {summaryRow.agencyCode} • {summaryRow.members?.length ?? 0} medewerkers
                            </small>
                          </summary>

                          <div className={styles.memberList}>
                            {summaryRow.members?.map((member) => (
                              <article key={member.cleaner} className={rowClassName(member)}>
                                <div>
                                  <strong>{member.cleaner}</strong>
                                  <span>
                                    {member.personnelCheckExcluded
                                      ? "Personeel check uitgezonderd"
                                      : member.personnelName
                                        ? `Personeel: ${member.personnelName}`
                                        : "Personeel: niet gevonden"}
                                  </span>
                                  <span>{memberTypeBreakdown(member, result.types)}</span>
                                </div>
                                <b>{formatCount(member.total)}</b>
                              </article>
                            ))}
                          </div>
                        </details>
                      ) : (
                        summaryRow.cleaner
                      )}
                    </th>
                    {result.types.map((type) => {
                      const value = summaryRow.byType[type] ?? 0;
                      return (
                        <td key={type} className={valueClassName(value, styles.cleanedValue)}>
                          {formatCount(value)}
                        </td>
                      );
                    })}
                    <td className={valueClassName(summaryRow.huisdieren, styles.huisdierenValue)}>
                      {formatCount(summaryRow.huisdieren)}
                    </td>
                    <td className={valueClassName(summaryRow.bedOpmaak, styles.bedOpmaakValue)}>
                      {formatCount(summaryRow.bedOpmaak)}
                    </td>
                    <td className={valueClassName(summaryRow.total, styles.totalValue, styles.totalCell)}>
                      {formatCount(summaryRow.total)}
                    </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot>
                <tr>
                  <th></th>
                  <th>Totaal</th>
                  {result.types.map((type) => {
                    const value = typeTotals[type] ?? 0;
                    return (
                      <td key={type} className={valueClassName(value, styles.cleanedValue)}>
                        {formatCount(value)}
                      </td>
                    );
                  })}
                  <td className={valueClassName(huisdierenTotal, styles.huisdierenValue)}>{formatCount(huisdierenTotal)}</td>
                  <td className={valueClassName(bedOpmaakTotal, styles.bedOpmaakValue)}>{formatCount(bedOpmaakTotal)}</td>
                  <td className={valueClassName(grandTotal, styles.totalValue)}>{formatCount(grandTotal)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      )}
    </main>
  );
}
